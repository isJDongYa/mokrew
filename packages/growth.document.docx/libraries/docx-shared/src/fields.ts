// Shared DOCX projections may arrive through structured clone or from a native
// document. Check each container before reading its fields.
type Fields = Record<string, unknown>;

export function isObject(value: unknown): value is Fields {
  return !!value && typeof value === 'object' && !Array.isArray(value);
}

export function isList<T extends readonly unknown[]>(value: T | undefined): value is T;
export function isList(value: unknown): value is unknown[];
export function isList(value: unknown): value is unknown[] {
  return Array.isArray(value);
}

export function object(value: unknown): Fields {
  return isObject(value) ? value : {};
}
