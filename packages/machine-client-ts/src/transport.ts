import { isBytes } from "./bytes.js";
import { containsMachineFrame, decodeFrames } from "./frames.js";
import { fault, MachineError, type CloseReport } from "./session-errors.js";
import type { JsonObject, Owner, SessionOptions } from "./types.js";

// An operation can lose the race. Always observe its eventual rejection and detach the timer/listener.
export function bounded<T>(operation: () => Promise<T>, ms: number, phase: string, signal?: AbortSignal): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    const abort = () => finish(() => reject(signal!.reason));
    const timer = setTimeout(() => finish(() => reject(new MachineError("timeout", phase, phase + "_timeout"))),
      Math.max(1, Math.ceil(ms)));
    function finish(done: () => void) {
      clearTimeout(timer);
      signal?.removeEventListener("abort", abort);
      done();
    }
    signal?.addEventListener("abort", abort, { once: true });
    if (signal?.aborted) return abort();
    try {
      operation().then(value => finish(() => resolve(value)), error => finish(() => reject(error)));
    } catch (error) {
      finish(() => reject(error));
    }
  });
}

export class Transport {
  private readonly streams: Promise<void>;
  private readonly exit: Promise<void>;
  private readonly issues: string[] = [];
  private writing: Promise<void> = Promise.resolve();
  private closing = false;
  private writeFailure?: MachineError;
  private eof = false;
  private stderrEnded = false;
  private exited = false;
  private cleanExit = false;
  private stopped = false;
  private terminated = false;
  private sent = false;
  private readonly readers = new Set<AsyncIterator<Uint8Array>>();

  constructor(
    private readonly owner: Owner,
    private readonly options: SessionOptions,
    private readonly fail: (error: MachineError) => void,
    private readonly receive: (message: JsonObject) => void,
  ) {
    this.exit = owner.exit.then(status => {
      this.exited = true;
      this.cleanExit = status.code === 0 && status.signal === null;
      if (!this.cleanExit) this.report(new MachineError("transport", "exit", "abnormal_exit"));
      else if (!this.closing) this.report(new MachineError("transport", "exit", "early_exit"));
    }).catch(error => this.report(fault(error, "exit", "transport")));
    this.streams = Promise.all([
      this.output().catch(error => this.report(fault(error, "stdout", "transport"))),
      this.diagnostics().catch(error => this.report(fault(error, "stderr", "transport"))),
    ]).then(() => {});
  }

  private report(error: MachineError) {
    this.issues.push(error.code);
    this.fail(error);
  }

  private async *read(source: AsyncIterable<Uint8Array>, stdout: boolean) {
    const reader = source[Symbol.asyncIterator]();
    this.readers.add(reader);
    let count = 0;
    try {
      while (this.readers.has(reader)) {
        if (++count % 1024 === 0) {
          await new Promise<void>(resolve => setTimeout(resolve, 0));
          if (!this.readers.has(reader)) return;
        }
        const item = await reader.next();
        if (item.done || !this.readers.has(reader)) return;
        if (!isBytes(item.value)) throw new MachineError("transport", "read", "invalid_chunk");
        if (stdout && item.value.length && !this.sent) throw new MachineError("protocol", "initialize", "early_data");
        yield item.value;
      }
    } finally {
      this.release(reader);
    }
  }

  private release(reader: AsyncIterator<Uint8Array>) {
    if (!this.readers.delete(reader)) return;
    void Promise.resolve().then(() => reader.return?.()).catch(() => {});
  }

  private async output() {
    let count = 0;
    for await (const message of decodeFrames(this.read(this.owner.stdout, true))) {
      try {
        this.receive(message);
        // A pipe already buffered with many small frames must not starve cancellation or close timers.
        if (++count % 64 === 0) await new Promise<void>(resolve => setTimeout(resolve, 0));
      } catch (error) {
        throw fault(error, "receive", "protocol");
      }
    }
    this.eof = true;
    if (!this.closing) throw new MachineError("transport", "stdout", "early_eof");
  }

  private async diagnostics() {
    let bytes = new Uint8Array();
    let used = 0;
    for await (const chunk of this.read(this.owner.stderr, false)) {
      const required = used + chunk.length;
      if (required > this.options.stderrBytes) throw new MachineError("limit", "stderr", "stderr_limit");
      if (required > bytes.length) {
        const grown = new Uint8Array(Math.min(this.options.stderrBytes, Math.max(required, bytes.length * 2, 1024)));
        grown.set(bytes);
        bytes = grown;
      }
      bytes.set(chunk, used);
      used = required;
    }
    this.stderrEnded = true;
    if (containsMachineFrame(bytes.subarray(0, used))) throw new MachineError("protocol", "stderr", "stderr_frame");
  }

  // Registration and dispatch share a turn. A reply to an unsent request cannot match.
  send(frame: Uint8Array, register: () => void): Promise<void> {
    const written = this.writing.then(() => {
      if (this.closing || this.exited || this.eof) throw new MachineError("transport", "write", "input_closed");
      register();
      this.sent = true;
      return this.owner.write(frame);
    });
    this.writing = written.catch(error => {
      const failure = fault(error, "write", "transport");
      if (failure.phase === "write") this.writeFailure = failure;
      this.report(failure);
    });
    return written;
  }

  private async confirm(signal: AbortSignal) {
    const confirmed = await this.owner.confirmStopped(signal);
    if (signal.aborted) return;
    this.stopped = confirmed === true;
    if (!this.stopped) throw new MachineError("ownership", "close", "stop_unconfirmed");
  }

  async close(): Promise<Omit<CloseReport, "callbacksPending">> {
    this.closing = true;
    const normal = new AbortController();
    const drain = Promise.all([this.exit, this.streams]);
    const shutdown = async () => {
      await this.writing;
      if (this.writeFailure) throw this.writeFailure;
      if (normal.signal.aborted) return;
      await this.owner.endInput();
      await drain;
      if (!normal.signal.aborted) await this.confirm(normal.signal);
    };
    try {
      await bounded(shutdown, this.options.closeTimeoutMs, "close");
    } catch (error) {
      normal.abort();
      if (error !== this.writeFailure) this.report(fault(error, "close", "transport"));
      const forced = new AbortController();
      this.terminated = true;
      const terminate = async () => {
        try {
          await this.owner.terminate();
        } catch (failure) {
          this.report(fault(failure, "terminate", "ownership"));
        }
        if (!forced.signal.aborted) await this.confirm(forced.signal);
      };
      try {
        await bounded(() => Promise.all([terminate(), drain]), this.options.terminateTimeoutMs, "terminate");
      } catch (failure) {
        this.report(fault(failure, "terminate", "ownership"));
      } finally {
        forced.abort();
      }
    } finally {
      normal.abort();
      for (const reader of this.readers) this.release(reader);
    }
    return {
      eof: this.eof, stderrEnded: this.stderrEnded, exited: this.exited, cleanExit: this.cleanExit,
      terminated: this.terminated, stopped: this.stopped, issues: Object.freeze([...this.issues]),
    };
  }
}
