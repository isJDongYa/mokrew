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
import { either, finite, flag, list, nullable, optional, shape, text } from '@mokrew/contracts/response-checks';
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

export const analysisValue = nullable(either(text, finite, flag));
export const analysisRows = list(shape({
  kind: text,
  fields: list(shape({cell: text, value: analysisValue, formula: optional(text)})),
}));

// HTMLSelectElement.value is a string even for a finite set of choices.
// Read the key from the rendered option list before constructing an edit.
export function choiceSelect<T extends string>(control: HTMLSelectElement, choices: readonly (readonly [T, string])[]) {
  return Object.assign(control, {
    selectedValue(): T {
      const option = choices.find(([key]) => key === control.value);
      if (!option) throw new Error(control.ariaLabel ?? 'Missing workbook choice');
      return option[0];
    },
  });
}
