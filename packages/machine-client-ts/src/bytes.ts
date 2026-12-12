// A desktop plugin can receive a Node Buffer or Uint8Array from another window.
export function isBytes(value: unknown): value is Uint8Array {
  return ArrayBuffer.isView(value) && Object.prototype.toString.call(value) === "[object Uint8Array]";
}
