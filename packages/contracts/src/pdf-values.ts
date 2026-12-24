import { finite, isList, numbers } from './field-values.js';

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

export function isGlyphRun(value: unknown): value is [string, number, ...unknown[]][] {
  if (!isList(value)) return false;
  for (const glyph of value) if (!isGlyphAdvance(glyph)) return false;
  return true;
}

export function isQuad(value: unknown): value is [number, number, number, number, number, number, number, number] {
  return isList(value) && value.length === 8 && numbers(value);
}
