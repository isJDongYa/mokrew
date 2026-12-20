import { numeric, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { availableWorksheetName } from '@mokrew/xlsx-shared/worksheet-name';
import type { mountSheetView } from './sheet-view.js';

type Options = Parameters<typeof mountSheetView>[3];
type Binding = {
  revision: number;
  signal: AbortSignal;
  editable: boolean;
  storage: string;
  request: (fields: Fields, signal: AbortSignal) => Promise<{ document: { revision: number }; content: Fields }>;
  dispatch: (command: Fields) => Promise<void>;
};

export function workbookFinalized(workbook: Fields) {
  return records(object(workbook.documentProperties).custom).some(row => row.name === '_MarkAsFinal' && row.value === true);
}

// Bind both worksheet windows to the same AST projection. Never reuse a late
// read across a revision, even if the active sheet happens to have the same ID.
export function workbookView(workbook: Fields, binding: Binding) {
  const { signal, revision, storage, editable, request, dispatch } = binding;
  const sheets = records(workbook.sheets) as unknown as Options['sheets'];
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
      definedNames: records(workbook.definedNames) as unknown as Options['definedNames'],
      customViews: records(workbook.customWorkbookViews) as unknown as Options['customViews'],
    },
  };
}
