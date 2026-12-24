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
import { isList, object } from './fields.js';
import { sha256Hex } from '@mokrew/document/metadata/sha256';

// Only logical addresses and resolved metrics cross the device boundary.
// Neither the running task nor the view is needed to read a saved cursor.
export type DocxRemainder = {
  remaining: number; paragraph?: string; offset: number;
};
export type DocxTableCursor = {
  row: number; rowId: string; continued: boolean;
  expansions: [start:number,end:number,headings:number][];
  cells: (DocxRemainder & { id: string; column: number; span: number })[];
};
export type DocxPageCursor<Outline> = {
  completed: number; section: number; sectionId: string;
  previousColumn: number; nextColumn: number; widths: number[];
  next: { block: number; id: string; offset: number };
  table?: DocxTableCursor;
  notes: (DocxRemainder & { id: string; continued: boolean })[];
  numbering: {
    nextLabel: number;
    chapter?: {section: string; prefix: string};
    lines?: { sectionId:string; next:number; countedTables:string[] };
    assigned: string[]; labels: [string,string][];
    owners: [string,number][]; pages: [string,number][];
  };
  wrap: Outline[];
};
export type DocxPageCheckpoint<T> = {
  schema: 1; identity: string; state: DocxPageCursor<T>; checksum: string;
};
export function docxCheckpointIdentity(word:unknown, revision:number, environment:unknown) {
  if (!Number.isSafeInteger(revision) || revision<0) throw new RangeError('Invalid Word layout revision');
  return sha256Hex(JSON.stringify([word,revision,environment]));
}
// The persisted representation drops optional properties set to undefined.
// Verify the round trip against the typed cursor, including generic outlines,
// before returning the detached JSON data. Metrics must be finite.
function matchesCursorValue(input: unknown, parsed: unknown): boolean {
  if (input === parsed) return true;
  if (!input || !parsed || typeof input !== 'object' || typeof parsed !== 'object') return false;
  if (isList(input) !== isList(parsed)) return false;
  const entries = (value: object) => isList(value) ? Object.entries(value) : Object.entries(object(value));
  const source = entries(input);
  const target = new Map(entries(parsed));
  for (const [key, value] of source) {
    if (value === undefined && !isList(input)) continue;
    if (!target.has(key) || !matchesCursorValue(value, target.get(key))) return false;
    target.delete(key);
  }
  return target.size === 0;
}

function sameCursor<T>(input: DocxPageCursor<T>, parsed: unknown): parsed is DocxPageCursor<T> {
  return matchesCursorValue(input, parsed);
}

function unpackCursor<T>(state: DocxPageCursor<T>, data: string): DocxPageCursor<T> {
  const parsed: unknown = JSON.parse(data);
  if (!sameCursor(state, parsed)) throw new TypeError('Invalid DOCX page checkpoint data');
  return parsed;
}

export function saveDocxPageCheckpoint<T>(identity:string, state:DocxPageCursor<T>):DocxPageCheckpoint<T> {
  const data=JSON.stringify(state);
  return {schema:1,identity,state:unpackCursor(state,data),checksum:sha256Hex(identity+data)};
}
export function resumeDocxPageCheckpoint<T>(identity:string, checkpoint:DocxPageCheckpoint<T>):DocxPageCursor<T> {
  const data=JSON.stringify(checkpoint.state);
  if (checkpoint.schema!==1 || identity!==checkpoint.identity || sha256Hex(identity+data)!==checkpoint.checksum)
    throw Object.assign(new Error('此分页断点不再适用于当前文档或设备，请重新分页。'),{code:'docx-checkpoint-stale'});
  return unpackCursor(checkpoint.state,data);
}
