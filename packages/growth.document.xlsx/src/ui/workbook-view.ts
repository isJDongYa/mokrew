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
import type { SpreadsheetEdit } from './sheet-workbench.js';
import { isSheetList, isSheetRecord, recordsOf, numericFields, optionalText } from './sheet-inputs.js';
import { numeric, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { availableWorksheetName } from '@mokrew/xlsx-shared/worksheet-name';
import type { mountSheetView } from './sheet-view.js';

type Options = Parameters<typeof mountSheetView>[3];
type ViewOwner = { storage(suffix: string): string };

// Attachments have a document identity but no file until the first successful
// save. A later file-tree open creates a different identity for the same path.
export function workbookStorage(app: ViewOwner, id: string, workspace?: string, path?: string): string {
  return path ? app.storage(':document-sheet-file:' + JSON.stringify([workspace, path]))
    : app.storage(':document-sheet:' + id);
}

export function bindWorkbookFile(app: ViewOwner, id: string, workspace: string | undefined, path: string,
    store?: Storage): string {
  const from = workbookStorage(app, id);
  const to = workbookStorage(app, id, workspace, path);
  if (from === to) return to;
  // The active sheet and each sheet's viewport are independent preferences.
  // An existing destination value wins even if its parent has no record.
  const source: string[] = [];
  const copied = new Map<string, string>();
  try {
    store ??= localStorage;
    for (let i = 0; i < store.length; i++) {
      const key = store.key(i);
      if (key === from || key?.startsWith(from + ':')) source.push(key);
    }
    for (const key of source) {
      const target = to + key.slice(from.length);
      const value = store.getItem(key);
      if (value === null || store.getItem(target) !== null) continue;
      store.setItem(target, value);
      copied.set(target, value);
    }
  } catch {
    // A partial copy would be mistaken for an existing view at the next
    // mount, overriding any movement since the failed save of preferences.
    try {
      for (const [key, value] of copied) if (store?.getItem(key) === value) store.removeItem(key);
    } catch { /* Access may have been revoked while the tab was open. */ }
    return from;
  }
  try {
    for (const key of source) store.removeItem(key);
  } catch { /* The complete file view already owns all preferences. */ }
  return to;
}

type Binding = {
  revision: number;
  signal: AbortSignal;
  editable: boolean;
  storage: string;
  request: (fields: Fields, signal: AbortSignal) => Promise<{ document: { revision: number }; content: Fields }>;
  dispatch: (command: SpreadsheetEdit) => Promise<void>;
};

function isWorksheet(value: Fields): value is Options['sheets'][number] {
  const layout = value.layout;
  return typeof value.id === 'string' && typeof value.name === 'string'
    && numericFields(value,'maxRow','maxColumn') && optionalText(value.state) && optionalText(value.kind)
    && (layout === undefined || isSheetRecord(layout)
      && (layout.rows === undefined || recordsOf(layout.rows, entry => typeof entry.row === 'number'))
      && (layout.columns === undefined || recordsOf(layout.columns, entry => numericFields(entry,'min','max'))))
    && (value.merges === undefined || recordsOf(value.merges, entry => numericFields(entry,'startRow','endRow','startColumn','endColumn')))
    && (value.drawings === undefined || isSheetList(value.drawings) && value.drawings.every(isSheetRecord));
}

function isDefinedRange(value: Fields): value is Options['definedNames'][number] {
  return typeof value.name === 'string' && [value.scope,value.sheet,value.start,value.end].every(optionalText);
}

function isWorkbookView(value: Fields): value is Options['customViews'][number] {
  return typeof value.name === 'string' && typeof value.guid === 'string' && typeof value.activeSheet === 'number';
}

export function workbookFinalized(workbook: Fields) {
  return records(object(workbook.documentProperties).custom).some(row => row.name === '_MarkAsFinal' && row.value === true);
}

// Bind both worksheet windows to the same AST projection. Never reuse a late
// read across a revision, even if the active sheet happens to have the same ID.
export function workbookView(workbook: Fields, binding: Binding) {
  const { signal, revision, storage, editable, request, dispatch } = binding;
  const sheets = records(workbook.sheets).map(sheet => {
    const outline = sheet.maxRow === undefined || sheet.maxColumn === undefined
      ? { ...sheet, maxRow: sheet.maxRow ?? 1, maxColumn: sheet.maxColumn ?? 1 } : sheet;
    if (!isWorksheet(outline)) throw new Error('Invalid workbook sheet outline');
    return outline;
  });
  const calculation = object(workbook.calculation);
  const finalized = workbookFinalized(workbook);
  const duplicateName = (name: string) => availableWorksheetName(name, new Set(sheets.map(sheet => sheet.name.toLocaleLowerCase('und'))));
  const tabCommands: Options['tabCommands'] = editable && !finalized && object(workbook.protection).lockStructure !== true ? {
    move: (sheetId, position) => dispatch({ kind: 'workbook.moveSheet', sheetId, position }),
    rename: (sheetId, name) => dispatch({ kind: 'workbook.renameSheet', sheetId, name }),
    copy: (sheetId, position) => dispatch({ kind: 'workbook.copySheet', sheetId, position,
      name: duplicateName(sheets.find(item => item.id === sheetId)?.name || 'Sheet') }),
  } : undefined;
  const saved = localStorage.getItem(storage);
  const index = saved === null ? NaN : Number(saved);
  const initial = Number.isInteger(index) && index >= 0 && index < sheets.length
    ? index : numeric(records(workbook.views)[0]?.activeTab);
  const read: Options['read'] = async (fields, cancellation) => {
    const reply = await request(fields, cancellation);
    if (signal.aborted || cancellation.aborted || reply.document.revision !== revision) {
      throw new DOMException('The worksheet projection is no longer current.', 'AbortError');
    }
    return reply.content;
  };
  return {
    duplicateName, tabCommands, finalized, initial, calculation,
    reservedNames: records(workbook.definedNameEntries).map(row => stringValue(row.name)),
    source: {
      signal, revision, read, sheets,
      referenceMode: calculation.referenceMode === 'R1C1' ? 'R1C1' as const : 'A1' as const,
      definedNames: records(workbook.definedNames).filter(isDefinedRange),
      customViews: records(workbook.customWorkbookViews).filter(isWorkbookView),
    },
  };
}
