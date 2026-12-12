# DocWen Machine client

This package supplies typed interfaces and framed JSON for local DocWen integrations.
The host owns process creation, file permissions, staging and publication. It must install
DocWen separately. The client has no runtime dependencies.

## Build and test

Use Node 24.23.0 and npm 11.17.0. From this directory run `npm ci`, `npm run check`
and `npm audit`. To inspect the package after a clean build, run `npm pack --dry-run`.
The ESM entry point and TypeScript declarations are under `dist/`. The package version
is independent of the DocWen product version and Machine protocol negotiation.

## Session ownership

Use `withMachine` for a complete conversation. Provide a process owner, one absolute
deadline on the same clock as `now`, bounded cleanup times, and the host's version
and input policies. Return the process owner synchronously from `start`. Report asynchronous
startup via `owner.ready`. If creation throws, the launcher must reclaim any partial process.
Use view `2.0` for baseline calls. Select `2.1` for resource analysis
and bound export. Always check the returned catalog for both operations.
Plan a bound export in the same session as the latest completed analysis.
Reuse the same source handle, sparse options and segments. Only bindings and
optional proofreading may be added. The client checks the analysis digest and
effective options before returning a plan. Reanalyze after changing the source
or settings.

```ts
import { supportsCapability, withMachine, type SessionOptions } from "@zhyx91/docwen-machine-client";

export async function available(options: SessionOptions) {
  return withMachine(options, async session => {
    const { capabilities } = await session.query("capability/list", {});
    return capabilities.filter(item => supportsCapability(item) && item.availability !== "unavailable");
  });
}
```

Plan with an item from the current catalog and an empty private stage. Use the returned
plan once in that same session. Supply `confirmed` only after the required user decision.
The host rechecks authority before execution and captures verified private copies. Deliver
them only after `withMachine` resolves and the destination has been checked again.
On failure inspect the task outcome and shutdown report separately. Never delete a stage
whose owner may still be active. Keep raw diagnostics and host paths out of public logs.

`verifyText` accepts the exact input bytes or an unmodified string and a host SHA-256
function. Convert diagnostic spans with `toUtf16Diagnostics` against those verified
snapshots before applying edits. Markdown evidence must pair its diagnostic code
with the documented severity and allowed fix. Renderer warnings carry no fixes.
Coordinate conversion does not authorize a rewrite. Before committing any change,
verify the source again and check that the fix still applies to that document.

For a v2 proofreading report, use
`verifyProofreadSource` with the exact source and `parseProofreadReport` with the
captured bytes, verified snapshot and effective checks. Reject invalid reports. Revalidate the original before writing.

For bound Markdown export, capture the private analysis file and call
`parseMarkdownAnalysis` with its original bytes, verified source, effective analysis
options and segment snapshots. Supply the analysis artifact from the verified bundle as
`artifact` so the client checks the captured bytes before resolving any occurrence.
Never derive this identity from a report provided by a user. Use
`buildMarkdownBindings` with the ordered decisions and linked inputs. Keep the same
source, segments, template and dialect through export. If either operation is absent
or a snapshot changes, stop and ask the user to update or restart.

## Framed JSON

```ts
import { decodeFrames, encodeFrame } from "@zhyx91/docwen-machine-client";

const frame = encodeFrame({ jsonrpc: "2.0", id: "1", method: "health/check", params: {} });
const received = decodeFrames((async function* () { yield frame; })());
for await (const message of received) {
  console.log(message.method);
}
```

This loopback example exercises framing only. A live client must initialize the session,
check the method-specific schema, correlate responses, and verify task and process
completion. Consume the iterator through EOF to detect a truncated tail. Inspect
stderr separately with `containsMachineFrame` on the complete, size-limited log buffer.

Frames contain one UTF-8 object and a canonical Content-Length header. The body limit
is 16 MiB. Use plain data and dense arrays. Parsed values are recursively frozen.
`FrameError.code` distinguishes malformed frames, duplicate keys, invalid Unicode
and client representation limits. The client accepts up to 128 nested containers,
requires finite numbers and safe integers, and rejects fractions that would round
to integers. These are local decoder constraints. They do not redefine Machine 2.0.

## Source and license

This package uses the MIT license in [LICENSE](LICENSE). Copyright (c) 2026 ZhengYX.
Its framing, host interface and wire type work builds on the MIT-licensed integration
clients in [Assistant](https://github.com/ZHYX91/obsidian-docwen-assistant/tree/0936c527cca60aec51dd77a0b22457940ae7e1ef/src/docwen),
[OpenClaw](https://github.com/ZHYX91/docwen-openclaw/tree/b006baee0b0e75e5077c78d954d05455d7f8cfbd/src/docwen)
and [DSH](https://github.com/ZHYX91/docwen-dsh/blob/61a69138758e9087cf0b91af9f66be639e4f79cc/src/machine.ts).
This license applies to this package only. The [DocWen specifications and test data](https://github.com/ZHYX91/docwen/tree/main/contracts)
retain their own license and are excluded from this runtime package.
