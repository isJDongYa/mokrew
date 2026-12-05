// @ts-nocheck
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { parseXlsxCellRangeReference } from '../spreadsheet/cellReference.js';
import { parseXlsxAutoFilter } from '../spreadsheet/filter.js';
import { buildXlsxAutoFilterElement } from '../spreadsheet/filterEditor.js';
import { wildcardExpression } from '../spreadsheet/formulaCalculation.js';
import { xlsxFilterKey } from '../spreadsheet/rowVisibilitySource.js';

const namespace = OOXML_NAMESPACE.spreadsheetml;
const MAX_FILTER_ROWS = 1_000_000;
const missingCache = Symbol('missing-cache');
const comparison = new Intl.Collator('und', { sensitivity: 'accent' });

export function normalizeXlsxFilterColumn(command, worksheet) {
  const range = parseXlsxCellRangeReference(command.reference ?? worksheet.autoFilter?.reference);
  const width = range.end.column - range.start.column + 1;
  if (!Number.isSafeInteger(command.columnId) || command.columnId < 0 || command.columnId >= width) {
    throw new RangeError(`XLSX filter column is outside 0:${width - 1}`);
  }
  if (range.end.row - range.start.row > MAX_FILTER_ROWS) {
    throw new RangeError(`XLSX filter range exceeds ${MAX_FILTER_ROWS} data rows`);
  }
  if (command.criteria === null) return { reference: range.reference, columnId: command.columnId, criteria: null };
  if (!['values', 'custom', 'color'].includes(command.criteria?.kind)) {
    throw new TypeError('XLSX filter column requires a value list, custom comparison, or color');
  }
  const criteria = command.criteria.kind === 'values'
    ? { ...command.criteria, dateGroups: command.criteria.dateGroups ?? [], values: command.criteria.values ?? [] } : command.criteria;
  const filter = buildXlsxAutoFilterElement('', namespace, {
    reference: range.reference, columns: [{ columnId: command.columnId, criteria }],
  });
  return { reference: range.reference, columnId: command.columnId,
    criteria: parseXlsxAutoFilter(filter, namespace, `${worksheet.id}:auto-filter`).columns[0].criteria };
}

export function updateXlsxFilterColumn(previous, edit, sheetId) {
  const sameRange = previous?.reference === edit.reference;
  const columns = sameRange ? [...previous.columns] : [];
  const at = columns.findIndex(column => column.columnId === edit.columnId);
  if (!edit.criteria) {
    if (at < 0) return previous;
    if (!columns[at].criteria) return previous;
    if (columns[at].hiddenButton || !columns[at].showButton) {
      const { criteria, ...column } = columns[at];
      columns[at] = Object.freeze(column);
    } else columns.splice(at, 1);
  } else {
    const column = at < 0 ? {
      id: `${sheetId}:auto-filter:column:${edit.columnId}`, columnId: edit.columnId, hiddenButton: false, showButton: true,
    } : columns[at];
    if (JSON.stringify(column.criteria) === JSON.stringify(edit.criteria)) return previous;
    const replacement = Object.freeze({ ...column, criteria: edit.criteria });
    if (at < 0) {
      const following = columns.findIndex(item => item.columnId > edit.columnId);
      columns.splice(following < 0 ? columns.length : following, 0, replacement);
    } else columns[at] = replacement;
  }
  return Object.freeze({
    ...(sameRange ? previous : { id: `${sheetId}:auto-filter`, reference: edit.reference }),
    columns: Object.freeze(columns.map((column, index) => Object.freeze({ ...column, index }))),
  });
}

export function xlsxFilterVisibility(worksheet) {
  if (worksheet.filterVisibility) return worksheet.filterVisibility;
  const manual = new Set();
  const excluded = new Set();
  const unattributed = new Set();
  const workbookFilter = worksheet.autoFilter?.columns.some(column => column.criteria) ? [worksheet.autoFilter.reference] : [];
  const tableFilters = (worksheet.tables ?? []).filter(table => table.autoFilter).map(table => table.range);
  const possibleFilters = [...workbookFilter, ...tableFilters].map(parseXlsxCellRangeReference);
  for (const row of worksheet.rows) {
    if (!row.hidden) continue;
    // SpreadsheetML stores one effective flag. An active filter can overlap a manual hide.
    if (possibleFilters.some(area => row.index > area.start.row && row.index <= area.end.row)) unattributed.add(row.index);
    else manual.add(row.index);
  }
  return Object.freeze({ manual, excluded, unattributed });
}

// SUBTOTAL uses the effect of current criteria even where an imported flag has no known origin.
export function xlsxFilterEffectRows(worksheet, sharedStrings, styles) {
  const { excluded, unattributed } = xlsxFilterVisibility(worksheet);
  const filter = prepareFilter(worksheet, worksheet.autoFilter, sharedStrings, styles);
  return filter ? new Set([...excluded, ...[...unattributed].filter(row => filter.matches(row) === false)]) : excluded;
}

export function nextXlsxFilterVisibility(worksheet, autoFilter, sharedStrings, styles) {
  const previous = xlsxFilterVisibility(worksheet);
  const filter = prepareFilter(worksheet, autoFilter, sharedStrings, styles);
  const excluded = new Set();
  if (filter) {
    for (let row = filter.start; row <= filter.end; row++) {
      const matches = filter.matches(row);
      if (matches === false || matches === undefined && previous.excluded.has(row)) excluded.add(row);
    }
  }
  return Object.freeze({ manual: previous.manual, excluded, unattributed: previous.unattributed });
}

export function editXlsxManualRowVisibility(worksheet, command, visibility, sharedStrings, styles) {
  const manual = new Set(visibility.manual);
  const excluded = new Set(visibility.excluded);
  const unattributed = new Set(visibility.unattributed);
  if (command.hidden === true) manual.add(command.row);
  else manual.delete(command.row);
  unattributed.delete(command.row);
  if (prepareFilter(worksheet, worksheet.autoFilter, sharedStrings, styles)?.matches(command.row) === false) excluded.add(command.row);
  const changed = manual.has(command.row) !== visibility.manual.has(command.row)
    || excluded.has(command.row) !== visibility.excluded.has(command.row)
    || unattributed.has(command.row) !== visibility.unattributed.has(command.row);
  return { visibility: Object.freeze({ manual, excluded, unattributed }), changed };
}

export function retainXlsxFilterVisibility(previous, parsed) {
  let worksheets;
  for (const [id, worksheet] of previous.worksheets) {
    if (!worksheet.filterVisibility) continue;
    const restored = parsed.worksheets.get(id);
    if (!restored || restored.opaqueSource || restored.filterVisibility
      || xlsxFilterKey(worksheet.autoFilter) !== xlsxFilterKey(restored.autoFilter)) continue;
    const before = worksheet.rows.filter(row => row.hidden).map(row => row.index);
    const after = restored.rows.filter(row => row.hidden).map(row => row.index);
    if (before.length !== after.length || before.some((row, index) => row !== after[index])) continue;
    worksheets ??= new Map(parsed.worksheets);
    worksheets.set(id, Object.freeze({ ...restored, filterVisibility: worksheet.filterVisibility }));
  }
  return worksheets ? Object.freeze({ ...parsed, worksheets }) : parsed;
}

function prepareFilter(worksheet, autoFilter, sharedStrings, styles) {
  if (!autoFilter?.reference) return;
  const range = parseXlsxCellRangeReference(autoFilter.reference);
  const start = range.start.row + 1;
  const end = range.end.row;
  const columns = new Map(autoFilter.columns.filter(column => column.criteria).map(column => {
    const index = range.start.column + column.columnId;
    const criteria = column.criteria;
    return [index, { criteria, matches: compileCriteria(criteria,styles), cells: new Map() }];
  }));
  if (!columns.size) return;
  for (const cell of worksheet.cells) {
    if (cell.row >= start && cell.row <= end && columns.has(cell.column)) {
      const column = columns.get(cell.column);
      const value = column.criteria.kind === 'color'
        ? xlsxFilterRgb(worksheet.cellPresentations.get(cell.reference)?.resolvedStyle,column.criteria.cellColor) : filterValue(cell, sharedStrings);
      column.cells.set(cell.row,value ?? '');
    }
  }
  return {
    start, end,
    matches(row) {
      if (row < start || row > end) return true;
      let uncertain = false;
      for (const column of columns.values()) {
        const value = column.cells.get(row) ?? '';
        const result = value === missingCache ? undefined : column.matches(value);
        if (result === false) return false;
        if (result === undefined) uncertain = true;
      }
      return uncertain ? undefined : true;
    },
  };
}

function filterValue(cell, sharedStrings) {
  const content = cell.content;
  if (!content) return cell.formula ? missingCache : '';
  if (content.kind === 'inlineString') return content.value.text;
  if (content.kind === 'sharedString') return sharedStrings[content.index]?.text ?? missingCache;
  if (content.kind === 'date') return content.iso;
  if (content.kind === 'error') return content.code;
  return content.value ?? '';
}

export function xlsxFilterChoices(worksheet, columnId, sharedStrings, styles, display) {
  const filter = worksheet?.autoFilter;
  if (!filter?.reference) return { choices: [] };
  const range = parseXlsxCellRangeReference(filter.reference);
  if (!Number.isSafeInteger(columnId) || columnId < 0 || columnId > range.end.column-range.start.column) {
    throw new RangeError('Invalid worksheet filter column');
  }
  const column = range.start.column + columnId;
  const active = filter.columns.find(item => item.columnId === columnId);
  const otherColumns = filter.columns.filter(item => item.columnId !== columnId);
  const other = prepareFilter(worksheet,{ ...filter,columns:otherColumns },sharedStrings,styles);
  const selected = active?.criteria && prepareFilter(worksheet,{ ...filter,columns:[active] },sharedStrings,styles);
  let blanks = range.end.row-range.start.row;
  if (other) {
    blanks = 0;
    for (let row=other.start;row<=other.end;row++) if (other.matches(row) !== false) blanks++;
  }
  const choices = new Map();
  for (const cell of worksheet.cells) {
    if (cell.column !== column || cell.row <= range.start.row || cell.row > range.end.row || other?.matches(cell.row) === false) continue;
    const value = filterValue(cell,sharedStrings);
    if (value === '') continue;
    blanks--;
    if (value === missingCache) continue;
    const key = String(value);
    const folded = key.toLocaleLowerCase('und');
    const entry = choices.get(folded);
    const checked = selected?.matches(cell.row) !== false;
    if (entry) { entry.count++; entry.selected ||= checked }
    else choices.set(folded,{ key,label:display(cell.row,column) || key,count:1,selected:checked });
  }
  if (active?.criteria?.kind === 'values') for (const key of active.criteria.values) {
    const folded = key.toLocaleLowerCase('und');
    if (key && !choices.has(folded)) choices.set(folded,{ key,label:key,count:0,selected:true });
  }
  const result = [...choices.values()].sort((a,b) => comparison.compare(a.label,b.label));
  if (blanks > 0 || active?.criteria?.blank === true) result.push({
    key:'',label:'',count:blanks,selected:!selected || active.criteria.kind === 'values' && active.criteria.blank === true,
  });
  return { choices:result };
}

export function xlsxFilterRgb(style, cellColor) {
  const fill = style?.fill;
  const color = cellColor
    ? (fill?.pattern === 'solid' ? fill.foreground ?? fill.background : fill?.background)
    : style?.font?.color;
  return (color?.rgb ?? color?.sourceRgb)?.slice(-6).toUpperCase();
}

function compileCriteria(criteria,styles) {
  if (criteria.kind === 'color') {
    const color = xlsxFilterRgb(styles?.[criteria.differentialFormatId],criteria.cellColor);
    return value => color === undefined ? undefined : value === color;
  }
  if (criteria.kind === 'values') {
    const values = new Set(criteria.values.map(value => value.toLocaleLowerCase('und')));
    return value => {
      if (value === '' && criteria.blank === true) return true;
      if (values.has(String(value).toLocaleLowerCase('und'))) return true;
      return criteria.dateGroups.length ? undefined : false;
    };
  }
  if (criteria.kind !== 'custom') return () => undefined;
  const conditions = criteria.conditions.map(({ operator, value = '' }) => {
    const equality = operator === 'equal' || operator === 'notEqual';
    const wildcard = equality && /[*?~]/u.test(value) ? wildcardExpression(value) : undefined;
    const number = value.trim().length ? Number(value) : NaN;
    return candidate => {
      if (wildcard) return operator === 'equal' ? wildcard(String(candidate)) : !wildcard(String(candidate));
      if (Number.isFinite(number) && typeof candidate !== 'number') return false;
      const relative = Number.isFinite(number) ? candidate - number : comparison.compare(String(candidate), value);
      switch (operator) {
        case 'equal': return relative === 0;
        case 'notEqual': return relative !== 0;
        case 'greaterThan': return relative > 0;
        case 'greaterThanOrEqual': return relative >= 0;
        case 'lessThan': return relative < 0;
        case 'lessThanOrEqual': return relative <= 0;
      }
    };
  });
  return value => criteria.and ? conditions.every(matches => matches(value)) : conditions.some(matches => matches(value));
}
