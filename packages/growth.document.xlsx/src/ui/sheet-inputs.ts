/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import { isList } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';

export const isSheetRecord = (value: unknown): value is Fields =>
  value !== null && typeof value === 'object' && !isList(value);

export const isSheetList = (value: unknown): value is unknown[] => isList(value);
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

export function recordsOf(value: unknown, valid: (item: Fields) => boolean) {
  return isSheetList(value) && value.every(item => isSheetRecord(item) && valid(item));
}

export const textFields = (value: Fields, ...keys: string[]) =>
  keys.every(key => typeof value[key] === 'string');
export const numericFields = (value: Fields, ...keys: string[]) =>
  keys.every(key => typeof value[key] === 'number' && Number.isFinite(value[key]));
export const booleanFields = (value: Fields, ...keys: string[]) =>
  keys.every(key => typeof value[key] === 'boolean');
export const optionalText = (value: unknown) => value === undefined || typeof value === 'string';
export const nullableNumber = (value: unknown) => value === null || typeof value === 'number';

export function analysisRows(rows: unknown) {
  return recordsOf(rows, row => typeof row.kind === 'string' && recordsOf(row.fields,
    item => typeof item.cell === 'string' && 'value' in item && optionalText(item.formula)));
}
