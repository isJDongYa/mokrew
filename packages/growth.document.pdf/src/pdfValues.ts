// Preview, editor and clipboard values cross a structured-clone boundary.
// Test the container separately so callers must still check each field.
export function isList(value: unknown): value is unknown[] {
  return Array.isArray(value);
}

export function isObject(value: unknown): value is Record<string, unknown> {
  return value !== null && typeof value === 'object' && !Array.isArray(value);
}

export function finite(value: unknown): value is number {
  return typeof value === 'number' && Number.isFinite(value);
}

export function numbers(value: unknown): value is number[] {
  if (!isList(value)) return false;
  for (const entry of value) if (!finite(entry)) return false;
  return true;
}

export function strings(value: unknown): value is string[] {
  if (!isList(value)) return false;
  for (const entry of value) if (typeof entry !== 'string') return false;
  return true;
}

export function isPair(value: unknown): value is [number, number] {
  return isList(value) && value.length === 2 && finite(value[0]) && finite(value[1]);
}

export function isBox(value: unknown): value is [number, number, number, number] {
  return isList(value) && value.length === 4 && numbers(value);
}

export function isMatrix(value: unknown): value is [number, number, number, number, number, number] {
  return isList(value) && value.length === 6 && numbers(value);
}

export function isGlyphAdvance(value: unknown): value is [string, number, ...unknown[]] {
  return isList(value) && typeof value[0] === 'string' && finite(value[1]);
}
