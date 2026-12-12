// @ts-nocheck
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { parseXlsxCellRangeReference, parseXlsxCellReference } from '../spreadsheet/cellReference.js';
import { calculateXlsxModel } from '../spreadsheet/formulaCalculation.js';
import { recalculateXlsxWhatIfTables } from './whatIfAnalysis.js';
import { applyXlsxNumberFormatToPreviewCell } from './numberFormatView.js';

/** Recover modern spill errors when SpreadsheetML omitted their legacy-incompatible caches. */
export function deriveUncachedXlsxSpillErrors(ast) {
  if (!ast.workbook.calculation?.forceFullCalculation) return ast;
  const references = [];
  const uncached = new Map();
  for (const [sheetId, sheet] of ast.worksheets) {
    for (const cell of sheet.cells) {
      if (!cell.formula) continue;
      const missing = !cell.content || cell.content.kind === 'blank';
      if (missing) {
        const cells = uncached.get(sheetId) ?? new Set();
        cells.add(cell.reference);
        uncached.set(sheetId, cells);
      }
      if (cell.formula.kind === 'dynamicArray' && (missing || cell.content.code === '#SPILL!')) {
        references.push([sheetId, cell.reference]);
      }
    }
  }
  if (!references.length || !uncached.size) return ast;
  const calculation = calculateXlsxModel(ast.workbook, ast.worksheets, ast.sharedStrings, {
    references, preserveUnavailable: true, skipDataTables: true,
  });
  const spills = new Map();
  for (const [sheetId, cells] of uncached) {
    const errors = new Map();
    for (const reference of cells) {
      const result = calculation.value(sheetId, reference);
      if (result.kind === 'error' && result.code === '#SPILL!') errors.set(reference, result);
    }
    if (errors.size) spills.set(sheetId, errors);
  }
  if (!spills.size) return ast;
  const worksheets = new Map(ast.worksheets);
  for (const [sheetId, errors] of spills) {
    const sheet = worksheets.get(sheetId);
    worksheets.set(sheetId, Object.freeze({ ...sheet, cells: Object.freeze(sheet.cells.map(cell => errors.has(cell.reference)
      ? Object.freeze({ ...cell, content: errors.get(cell.reference), formulaResultSource: 'derived-on-open' }) : cell)) }));
  }
  const workbook = ast.preview.workbook;
  const sheets = workbook.sheets.map(sheet => {
    const errors = spills.get(sheet.id);
    if (!errors) return sheet;
    const rows = sheet.rows.map(row => !row.cells.some(cell => errors.has(cell.ref)) ? row : Object.freeze({ ...row,
      cells: Object.freeze(row.cells.map(cell => errors.has(cell.ref) ? Object.freeze({ ...cell, value: '#SPILL!',
        rawValue: '#SPILL!', occupied: true, textKind: 'error' }) : cell)),
    }));
    return Object.freeze({ ...sheet, rows: Object.freeze(rows) });
  });
  return Object.freeze({ ...ast, worksheets, preview: Object.freeze({ ...ast.preview,
    workbook: Object.freeze({ ...workbook, sheets: Object.freeze(sheets) }),
  }) });
}

export function recalculateXlsxAst(ast, selection, options) {
  const whatIfTables = recalculateXlsxWhatIfTables(ast,selection,options);
  const inputWorksheets = new Map(ast.worksheets);
  for (const [id,outputs] of whatIfTables) {
    const sheet=ast.worksheets.get(id);
    inputWorksheets.set(id,{...sheet,cells:sheet.cells.map(cell=>{
      const value=outputs.get(cell.reference);
      const content=value?.kind==='text' ? {kind:'formulaString',value:value.value} : value;
      return content ? {...cell,content} : cell;
    })});
  }
  const calculation = calculateXlsxModel(ast.workbook, inputWorksheets, ast.sharedStrings, {
    ...options, ...selection, preserveUnavailable: true,
    skipDataTables: (selection.automatic || selection.references !== undefined) && ast.workbook.calculation?.mode === 'autoNoTable',
  });
  const targets = new Set(calculation.targets);
  const unavailable = new Set(calculation.unavailable);
  const changes = new Map();
  const worksheets = new Map(ast.worksheets);
  const arraysBySheet = Map.groupBy(calculation.arrayFollowers.values(), follower => follower.sheetId);
  const pending = new Map(ast.formulaCacheEdits.map(edit => [edit.sheetId + '!' + edit.reference, edit]));
  const structuralChanges = [];
  const changedParts = [];
  const dirty = meta => meta.dirtyState === 'modified' ? meta : createNodeMeta({ ...meta, dirtyState: 'modified' });
  for (const [sheetId, sheet] of worksheets) {
    const cells = new Map();
    const ranges = new Map();
    const whatIfEdits=whatIfTables.get(sheetId);
    const followerEdits = new Map([...(whatIfEdits ?? []),...(arraysBySheet.get(sheetId) ?? []).map(entry => [entry.reference, entry.result])]);
    const originals = sheet.cells.slice();
    if (followerEdits.size) {
      const retained = new Set(originals.map(cell => cell.reference));
      for (const reference of followerEdits.keys()) {
        if (retained.has(reference)) continue;
        const { row, column } = parseXlsxCellReference(reference);
        originals.push({ id: sheet.id + ':cell:' + reference, reference, row, column, phonetic: false });
      }
      if (originals.length !== sheet.cells.length) originals.sort((a, b) => a.row - b.row || a.column - b.column);
    }
    for (const cell of originals) {
      const key = sheetId + '!' + cell.reference;
      const follower = followerEdits.has(cell.reference);
      const dynamicRange = calculation.dynamicRanges.get(key);
      if (!follower && !dynamicRange && (!targets.has(key) || unavailable.has(key))) continue;
      const result = follower ? followerEdits.get(cell.reference) : calculation.results.get(key);
      const content = result.kind === 'text' ? { kind: 'formulaString', value: result.value } : result;
      const oldRange = cell.formula?.range?.reference;
      const changedRange = dynamicRange && dynamicRange !== oldRange;
      const sameCache = (!cell.content && content.kind === 'blank')
        || cell.content?.kind === content.kind && cell.content.value === content.value && cell.content.code === content.code;
      if (!changedRange && sameCache) continue;
      const nodeId = `xlsx:cell:${sheetId}:${cell.reference}`;
      const savedRange = dynamicRange ?? pending.get(key)?.dynamicRange;
      pending.set(key, { sheetId, reference: cell.reference, result, ...(follower ? { arrayFollower: true } : {}),
        ...(savedRange ? { dynamicRange: savedRange } : {}) });
      cells.set(cell.reference, result);
      if (changedRange) {
        ranges.set(cell.reference, parseXlsxCellRangeReference(dynamicRange));
        structuralChanges.push(Object.freeze({ kind: 'property', nodeId, property: 'spillRange', before: oldRange, after: dynamicRange }));
      }
      if (!sameCache) structuralChanges.push(Object.freeze({ kind: 'property', nodeId, property: 'formulaCache', before: cell.content, after: content }));
    }
    if (!cells.size) continue;
    changes.set(sheetId, cells);
    changedParts.push(sheet.partPath);
    worksheets.set(sheetId, Object.freeze({
      ...sheet, meta: dirty(sheet.meta),
      cells: Object.freeze(originals.map(cell => {
        const value = cells.get(cell.reference);
        if (!value) return cell;
        const content = value.kind === 'text' ? Object.freeze({ kind: 'formulaString', value: value.value })
          : value.kind === 'blank' ? undefined : value;
        const range = ranges.get(cell.reference);
        const formula = range ? Object.freeze({ ...cell.formula, range }) : cell.formula;
        const storageType = { text: 'str', error: 'e', boolean: 'b' }[value.kind];
        return Object.freeze({ ...cell, content, storageType, formulaResultSource: 'calculated',
          ...(formula ? { formula } : {}) });
      })),
    }));
  }
  const calculationFinished = unavailable.size === 0;
  if (!changes.size) return { ast, changed: false, changedParts: [], calculationFinished };
  const dateSystem = ast.workbook.properties.dateSystem;
  const projectCell = (cell, result, model) => {
    let value = result.value ?? result.code ?? '';
    let rawValue = String(value);
    if (result.kind === 'boolean') {
      value = result.value ? 'TRUE' : 'FALSE';
      rawValue = result.value ? '1' : '0';
    }
    const next = { ...cell, value, rawValue, occupied: result.kind !== 'blank', textKind: result.kind,
      ...(calculation.arrayFollowers.has(model.id + '!' + cell.ref) ? { formulaBarValue: String(value), richText: undefined, ...(result.kind === 'blank' ? { hyperlink: undefined, cellImage: undefined } : {}) } : {}) };
    if (result.kind !== 'number' && result.kind !== 'text') return Object.freeze(next);
    const source = model.cellPresentations.get(cell.ref)?.resolvedStyle;
    return Object.freeze(applyXlsxNumberFormatToPreviewCell(next, value, cell.style?.numberFormat ?? 'General', dateSystem, source));
  };
  const workbookPreview = ast.preview.workbook;
  const sheets = workbookPreview.sheets.map(sheet => {
    const cells = changes.get(sheet.id);
    if (!cells) return sheet;
    const model = worksheets.get(sheet.id);
    if (!arraysBySheet.has(sheet.id) && !whatIfTables.has(sheet.id)) {
      return Object.freeze({ ...sheet, rows: Object.freeze(sheet.rows.map(row => {
        if (!row.cells.some(cell => cells.has(cell.ref))) return row;
        return Object.freeze({ ...row, cells: Object.freeze(row.cells.map(cell => cells.has(cell.ref)
          ? projectCell(cell, cells.get(cell.ref), model) : cell)) });
      })) });
    }
    const rows = new Map(sheet.rows.map(row => [row.index, { ...row, cells: [...row.cells] }]));
    const existing = new Set();
    for (const row of rows.values()) {
      row.cells = row.cells.map(cell => {
        if (!cells.has(cell.ref)) return cell;
        existing.add(cell.ref);
        return projectCell(cell, cells.get(cell.ref), model);
      });
    }
    for (const [ref, result] of cells) {
      if (existing.has(ref)) continue;
      const { row, column } = parseXlsxCellReference(ref);
      const current = rows.get(row) ?? { index: row, cells: [] };
      current.cells.push(projectCell({ ref, row, column }, result, model));
      current.cells.sort((a, b) => a.column - b.column);
      rows.set(row, current);
    }
    return Object.freeze({ ...sheet, rows: Object.freeze([...rows.values()].sort((a, b) => a.index - b.index)
      .map(row => Object.freeze({ ...row, cells: Object.freeze(row.cells) }))) });
  });
  const meta = dirty(ast.meta);
  const changedNodeIds = Object.freeze([...new Set(structuralChanges.map(change => change.nodeId))]);
  return Object.freeze({
    ast: Object.freeze({
      ...ast, meta, workbook: Object.freeze({ ...ast.workbook, meta }), worksheets,
      formulaCacheEdits: Object.freeze([...pending.values()].map(Object.freeze)),
      preview: Object.freeze({ ...ast.preview, workbook: Object.freeze({ ...workbookPreview, sheets: Object.freeze(sheets) }) }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...changedNodeIds])]),
    }),
    changed: true,
    calculationFinished,
    changedParts: Object.freeze(changedParts),
    changedNodeIds,
    structuralChanges: Object.freeze(structuralChanges),
    inverse: Object.freeze({ kind: 'xlsx.internal.restore', commandKind: 'workbook.recalculate' }),
  });
}
