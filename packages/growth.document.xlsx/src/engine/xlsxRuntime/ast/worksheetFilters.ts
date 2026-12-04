// @ts-nocheck
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { parseXlsxCellRangeReference } from '../spreadsheet/cellReference.js';
import { parseXlsxAutoFilter } from '../spreadsheet/filter.js';
import { buildXlsxAutoFilterElement } from '../spreadsheet/filterEditor.js';
import { wildcardExpression } from '../spreadsheet/formulaCalculation.js';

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

export function xlsxFilterVisibility(worksheet, sharedStrings, styles) {
  if (worksheet.filterVisibility) return worksheet.filterVisibility;
  const manual = new Set();
  const excluded = new Set();
  const filter = prepareFilter(worksheet, worksheet.autoFilter, sharedStrings, styles);
  for (const row of worksheet.rows) {
    if (!row.hidden) continue;
    // SpreadsheetML stores the effective mask. Failed rows in a saved filter are inferred
    // as filtered unless mokrew observed an explicit manual hide in this editing session.
    if (filter?.matches(row.index) === false) excluded.add(row.index);
    else manual.add(row.index);
  }
  return Object.freeze({ manual, excluded });
}

export function nextXlsxFilterVisibility(worksheet, autoFilter, sharedStrings, styles) {
  const previous = xlsxFilterVisibility(worksheet, sharedStrings, styles);
  const filter = prepareFilter(worksheet, autoFilter, sharedStrings, styles);
  const excluded = new Set();
  if (filter) {
    for (let row = filter.start; row <= filter.end; row++) {
      const matches = filter.matches(row);
      if (matches === false || matches === undefined && previous.excluded.has(row)) excluded.add(row);
    }
  }
  return Object.freeze({ manual: previous.manual, excluded });
}

export function retainXlsxFilterVisibility(previous, parsed) {
  let worksheets;
  for (const [id, worksheet] of previous.worksheets) {
    if (!worksheet.filterVisibility) continue;
    const restored = parsed.worksheets.get(id);
    if (!restored || restored.opaqueSource || filterKey(worksheet.autoFilter) !== filterKey(restored.autoFilter)) continue;
    const before = worksheet.rows.filter(row => row.hidden).map(row => row.index);
    const after = restored.rows.filter(row => row.hidden).map(row => row.index);
    if (before.length !== after.length || before.some((row, index) => row !== after[index])) continue;
    worksheets ??= new Map(parsed.worksheets);
    worksheets.set(id, Object.freeze({ ...restored, filterVisibility: worksheet.filterVisibility }));
  }
  return worksheets ? Object.freeze({ ...parsed, worksheets }) : parsed;
}

function filterKey(filter) {
  if (!filter) return '';
  const columns = filter.columns.filter(column => column.criteria).map(({ columnId, criteria }) => [columnId, criteria]);
  columns.sort(([left], [right]) => left - right);
  return JSON.stringify([filter.reference, columns]);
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
