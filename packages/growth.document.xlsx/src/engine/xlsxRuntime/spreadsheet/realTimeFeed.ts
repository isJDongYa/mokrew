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
import {isList} from './array.js';
import { offlineFormulaSources } from './offlineFormulaSources.js';

export type RtdScalar = number | boolean | string | null;
export type RtdValue = RtdScalar | RtdScalar[][];
export type RtdReader = (program: string, server: string, topics: RtdScalar[]) => { value: RtdValue | undefined } | undefined;
const maxFeedLength = 262_144;
const maxTopicCount = 253;

function isRecord(value: unknown): value is Record<string,unknown> {
  return !!value && typeof value === 'object' && !isList(value);
}
function record(value: unknown) {
  if (!isRecord(value)) throw new TypeError('Invalid real-time feed record');
  return value;
}

function scalar(value: unknown): value is RtdScalar {
  return value === null || typeof value === 'string' && value.length <= 32_767
    || typeof value === 'number' && Number.isFinite(value) || typeof value === 'boolean';
}

function feedValue(value: unknown): value is RtdValue {
  if (scalar(value)) return true;
  if (!isList(value) || !isList(value[0])) return false;
  const width = value[0].length;
  return width > 0 && width * value.length <= 10_000
    && value.every(row => isList(row) && row.length === width && row.every(scalar));
}

export function readXlsxRtdFeed(input: unknown): RtdReader {
  if (typeof input !== 'string' || input.length > maxFeedLength) throw new RangeError('The real-time feed must be a JSON file up to 256 KiB');
  const payload: unknown = JSON.parse(input);
  const { program, server = '', topics } = record(payload);
  if (typeof program !== 'string' || !program.trim() || program.length > 255 || typeof server !== 'string' || server.length > 255
      || !isList(topics) || !topics.length || topics.length > 1_000) throw new TypeError('Invalid real-time feed program, server or topics');
  const values = new Map<string, RtdValue>();
  for (const item of topics) {
    const { arguments: args, value } = record(item);
    if (!isList(args) || !args.length || args.length > maxTopicCount || !args.every(scalar) || !feedValue(value)) {
      throw new TypeError('Invalid real-time feed topic arguments or value');
    }
    const key = JSON.stringify(args);
    if (values.has(key)) throw new Error('The real-time feed contains duplicate topic arguments');
    values.set(key, value);
  }
  return (id, host, args) => id.toLowerCase() === program.toLowerCase() && host === server
    ? { value: values.get(JSON.stringify(args)) } : undefined;
}

type FormulaCell = { reference: string; formula?: { text?: string; masterText?: string } };
type Workbook = { worksheets: ReadonlyMap<string, { cells: readonly FormulaCell[] }> };

export function xlsxRtdReferences(ast: Workbook): [string, string][] {
  const references: [string, string][] = [];
  for (const [sheetId, sheet] of ast.worksheets) {
    for (const { formula, reference } of sheet.cells) {
      const text = formula?.text ?? formula?.masterText;
      if (text && offlineFormulaSources(text).includes('RTD')) references.push([sheetId,reference]);
    }
  }
  return references;
}
