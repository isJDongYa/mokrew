import { isObject } from './field-values.js';

// JSON.parse accepts every JSON shape. Its result belongs to a protocol
// only once that protocol has decoded or rejected it.
export function decodeJson<T>(text: string, decode: (value: unknown) => T): T {
  const raw: unknown = JSON.parse(text);
  return decode(raw);
}

export type Obj = Record<string, unknown>;
export function obj(value: unknown): Obj {
  return isObject(value) ? value : {};
}
export function array(value: unknown): unknown[] { return Array.isArray(value) ? value : [] }
export function str(value: unknown): string | undefined { return typeof value === 'string' ? value : undefined }
export function integer(value: unknown): number | undefined {
  return typeof value === 'number' && Number.isSafeInteger(value) && value >= 0 ? value : undefined;
}
