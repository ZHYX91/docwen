import type { JsonObject, JsonValue } from "./types.js";

export function check(condition: unknown): asserts condition {
  if (!condition) throw new TypeError("invalid_machine_message");
}

export function object(value: unknown, required?: string, optional = ""): JsonObject {
  check(value && typeof value === "object" && !Array.isArray(value));
  if (required !== undefined) {
    const keys = required ? required.split(" ") : [];
    const allowed = new Set([...keys, ...optional.split(" ").filter(Boolean)]);
    check(keys.every(key => Object.hasOwn(value, key)) && Object.keys(value).every(key => allowed.has(key)));
  }
  return value as JsonObject;
}

export function text(value: unknown, min = 1, max = Infinity): string {
  check(typeof value === "string" && value.length >= min && value.length <= max * 2);
  if (min > 1 || value.length > max) {
    let count = 0;
    for (const _ of value) count++;
    check(count >= min && count <= max);
  }
  return value;
}

export function validateLogicalPath(value: unknown): void {
  const path = text(value, 1, 1024);
  check(!/^[^/]*:|[\\\0]/u.test(path) && path.split("/").every(part => part && part !== "." && part !== ".."));
}

export function identifier(value: unknown): string {
  const id = text(value, 1, 128);
  check(/^[A-Za-z0-9][A-Za-z0-9._:-]*$/u.test(id));
  return id;
}

export function uint(value: unknown, min = 0): number {
  check(typeof value === "number" && Number.isSafeInteger(value) && value >= min);
  return value;
}

export function enumeration(value: unknown, choices: string): string {
  check(typeof value === "string" && choices.split(" ").includes(value));
  return value;
}

export function array(value: unknown, min = 0): readonly JsonValue[] {
  check(Array.isArray(value) && value.length >= min);
  return value as JsonValue[];
}

export function distinct<T>(values: readonly T[]): readonly T[] {
  check(new Set(values).size === values.length);
  return values;
}

export function strings(value: unknown, min = 0, choices?: string): readonly string[] {
  return distinct(array(value, min).map(item => choices ? enumeration(item, choices) : text(item)));
}

export function equal(a: unknown, b: unknown): boolean {
  if (a === b) return true;
  if (!a || !b || typeof a !== "object" || typeof b !== "object") return false;
  if (Array.isArray(a)) return Array.isArray(b) && a.length === b.length && a.every((item, i) => equal(item, b[i]));
  if (Array.isArray(b)) return false;
  const keys = Object.keys(a);
  return keys.length === Object.keys(b).length &&
    keys.every(key => Object.hasOwn(b, key) && equal((a as JsonObject)[key], (b as JsonObject)[key]));
}
