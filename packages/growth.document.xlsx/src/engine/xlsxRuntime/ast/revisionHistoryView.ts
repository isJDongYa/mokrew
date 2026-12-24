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
import type { DocumentFields } from '@mokrew/contracts/document-engine';
import { sheetAddress, sheetRange } from '@mokrew/document/sheet-layout';
import type { XlsxRevisionCell, XlsxRevisionRecord, XlsxWorkbookRevisionHistory } from '../spreadsheet/revisionHistory.js';

type Sheet = { id: string; name: string; sheetId?: number; state?: string; kind?: string };
type Shared = { text?: string };
type Position = { row: number; column: number };

type RevisionRow = { batch: XlsxWorkbookRevisionHistory['batches'][number]; record: XlsxRevisionRecord; depth: number };
const flattened = new WeakMap<XlsxWorkbookRevisionHistory, {
  summary: NonNullable<ReturnType<typeof revisionSummary>>; rows: RevisionRow[];
}>();

function revisionSummary(history: XlsxWorkbookRevisionHistory) {
  return { batchCount: history.batches.length, userCount: history.users.length,
    issueCount: history.issues.length, shared: history.headers?.shared, tracking: history.headers?.trackRevisions };
}

function revisionRows(history: XlsxWorkbookRevisionHistory) {
  let cached = flattened.get(history);
  if (cached) return cached;
  const rows: RevisionRow[] = [];
  for (const batch of history.batches.slice().reverse()) {
    function add(record: XlsxRevisionRecord, depth: number) {
      rows.push({ batch, record, depth });
      for (const item of record.changes) add(item, depth + 1);
    }
    for (const record of batch.records) add(record, 0);
  }
  cached = { summary: revisionSummary(history), rows };
  flattened.set(history, cached);
  return cached;
}

export function xlsxRevisionSummary(history?: XlsxWorkbookRevisionHistory) {
  if (!history) return;
  const { summary, rows } = revisionRows(history);
  return { ...summary, recordCount: rows.length };
}

function sameCell(value: string | undefined, cell: Position): boolean {
  return value?.split(/\s+/u).some(source => {
    const range = sheetRange(source);
    return range && range.start.row <= cell.row && cell.row <= range.end.row
      && range.start.column <= cell.column && cell.column <= range.end.column;
  }) ?? false;
}

function revisionValue(value: XlsxRevisionCell | undefined, sharedStrings: readonly Shared[] = []): string | undefined {
  if (!value) return;
  if (value.formula !== undefined) return '=' + value.formula;
  if (value.type === 's') return value.value === undefined ? undefined : sharedStrings[Number(value.value)]?.text;
  if (value.type === 'b') return value.value === '1' || value.value === 'true' ? 'TRUE' : 'FALSE';
  return value.value;
}

export function readXlsxRevisionHistory(history: XlsxWorkbookRevisionHistory | undefined, sheets: readonly Sheet[],
  sharedStrings: readonly Shared[] = [], request: DocumentFields) {
  if (!history) return { total: 0, items: [], users: [], issues: [] };
  const { rows, summary } = revisionRows(history);
  const sheetByHistoricId = new Map(sheets.map(sheet => [sheet.sheetId, sheet]));
  const sheet = typeof request.sheet === 'string' ? sheets.find(item => item.id === request.sheet) : undefined;
  const point = typeof request.cell === 'string' ? sheetAddress(request.cell) : undefined;
  const scope = sheet && point ? rows.filter(({ record }) =>
    record.historicalSheetId === sheet.sheetId && sameCell(record.reference, point)
    || record.sourceSheetId === sheet.sheetId && sameCell(record.sourceReference, point)) : rows;
  const number = (value: unknown, fallback: number) => typeof value === 'number' && Number.isSafeInteger(value) ? value : fallback;
  const offset = Math.max(0, number(request.offset, 0));
  const size = Math.min(100, Math.max(1, number(request.size, 32)));
  const items = scope.slice(offset, offset + size).map(({ batch, record, depth }) => {
    const current = record.historicalSheetId === undefined ? undefined : sheetByHistoricId.get(record.historicalSheetId);
    const source = record.sourceSheetId === undefined ? undefined : sheetByHistoricId.get(record.sourceSheetId);
    const addr = record.reference?.split(/\s+/u)[0];
    const range = addr && sheetRange(addr);
    const navigable = current && current.kind === 'worksheet' && current.state === 'visible' && range;
    const alternate = record.kind === 'rm' ? record.sourceReference : record.attributes.oldName;
    return {
      id: record.id, batch: batch.id, depth, kind: record.kind, revisionId: record.revisionId, historicalSheetId: record.historicalSheetId,
      author: batch.author, dateTime: batch.dateTime, reviewed: record.revisionId !== undefined && batch.reviewedIds.includes(record.revisionId),
      sheet: current?.name, sourceSheet: source?.name, reference: record.reference,
      navigate: navigable ? { sheet: current.id, start: addr.split(':')[0], end: addr.split(':').at(-1) } : undefined,
      before: revisionValue(record.before, sharedStrings) ?? alternate, after: revisionValue(record.after, sharedStrings)
        ?? record.attributes.newName ?? record.attributes.name,
      action: record.attributes.action, rejected: ['1', 'true'].includes(record.attributes.ua ?? ''),
      restored: ['1', 'true'].includes(record.attributes.ra ?? ''),
    };
  });
  return { ...summary, total: scope.length, offset, items, users: history.users, issues: history.issues,
    sheetFilter: sheet?.name, cellFilter: point ? request.cell : undefined,
    header: history.headers, batches: history.batches.map(batch => ({
      id: batch.id, author: batch.author, dateTime: batch.dateTime, logPart: batch.logPart, maxSheetId: batch.maxSheetId,
      revisions: batch.records.length, minRevisionId: batch.minRevisionId, maxRevisionId: batch.maxRevisionId,
      sheetIds: batch.sheetIds.map(value => ({ historicalId: value, current: sheetByHistoricId.get(value)?.id,
        name: sheetByHistoricId.get(value)?.name })),
    })) };
}
