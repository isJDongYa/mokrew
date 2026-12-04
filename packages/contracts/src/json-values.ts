export type Obj = Record<string, unknown>;
export function obj(value: unknown): Obj {
  return value && typeof value === 'object' && !Array.isArray(value) ? value as Obj : {};
}
export function array(value: unknown): unknown[] { return Array.isArray(value) ? value : [] }
export function str(value: unknown): string | undefined { return typeof value === 'string' ? value : undefined }
export function integer(value: unknown): number | undefined {
  return typeof value === 'number' && Number.isSafeInteger(value) && value >= 0 ? value : undefined;
}
