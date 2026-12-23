import type { Fields } from '@mokrew/contracts/field-values';

export const isSheetRecord = (value: unknown): value is Fields =>
  value !== null && typeof value === 'object' && !Array.isArray(value);

export const isSheetList = (value: unknown): value is unknown[] => Array.isArray(value);
export const isStringList = (value: unknown): value is string[] =>
  isSheetList(value) && value.every(item => typeof item === 'string');
export const isNumberList = (value: unknown): value is number[] =>
  isSheetList(value) && value.every(item => typeof item === 'number');

export function readSheetSettings(raw: string | null): Fields {
  if (!raw) return {};
  const stored: unknown = JSON.parse(raw);
  return isSheetRecord(stored) ? stored : {};
}

// Revision stamps are supplied by a pinned workbook read. A later action must
// compare the same generation and calculation environment before publishing.
export function sheetRevision(value: unknown) {
  if (!isSheetList(value)) return;
  const [id, generation, , environmentRevision] = value;
  if (typeof id !== 'string' || !id || typeof generation !== 'number' || !Number.isSafeInteger(generation)
    || environmentRevision !== undefined && typeof environmentRevision !== 'number') return;
  return { id, generation, environmentRevision };
}

export function isAbortError(error: unknown) {
  return error !== null && typeof error === 'object' && 'name' in error && error.name === 'AbortError';
}
