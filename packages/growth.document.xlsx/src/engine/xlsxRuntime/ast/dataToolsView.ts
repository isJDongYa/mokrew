// @ts-nocheck
import { calculateXlsxModel } from '../spreadsheet/formulaCalculation.js';
import { formatXlsxCellReference, parseXlsxCellRangeReference, parseXlsxCellReference, MAX_XLSX_COLUMN, MAX_XLSX_ROW } from '../spreadsheet/cellReference.js';

const limit = 1_000_000;
const address = (row, column) => formatXlsxCellReference({ row, column });
const supportedTypes = new Set(['auto', 'text', 'number', 'date', 'logical', 'skip']);

export function dataToolContext(ast, edit) {
  const sheet = ast.worksheets.get(edit.sheetId);
  if (!sheet || sheet.opaqueSource) throw new Error(`XLSX worksheet is unavailable: ${edit.sheetId}`);
  const range = parseXlsxCellRangeReference(edit.range);
  const width = range.end.column - range.start.column + 1;
  const height = range.end.row - range.start.row + 1;
  if (width * height > limit) throw new RangeError(`XLSX data tool range exceeds ${limit} cells`);
  const cells = new Map(sheet.cells.map(cell => [cell.reference, cell]));
  let calculation;
  function value(ref) {
    const cell = cells.get(ref);
    if (!cell?.content && !cell?.formula) return { kind: 'blank' };
    calculation ??= calculateXlsxModel(ast.workbook, ast.worksheets, ast.sharedStrings, { references: [] });
    return calculation.readAt(sheet.id, ref);
  }
  return { sheet, range, cells, width, height, value };
}

import {fixedWidthColumns} from './columnBreaks.js';

export function planTextToColumns(ast, edit) {
  const { sheet, range, cells, value, width } = dataToolContext(ast, edit);
  if (width !== 1) throw new Error('XLSX text-to-columns source must contain exactly one column');
  const fixed = edit.breaks===undefined?undefined:fixedWidthColumns(edit.breaks);
  const delimiter = edit.delimiter;
  const qualifier = edit.qualifier === 'none' ? undefined : (edit.qualifier ?? '"');
  if (!fixed && (typeof delimiter !== 'string' || Array.from(delimiter).length !== 1 || /[\r\n]/u.test(delimiter)
    || qualifier === delimiter || qualifier !== undefined && !['"', "'"].includes(qualifier))) {
    throw new TypeError('Invalid XLSX field delimiter or qualifier');
  }
  const target = parseXlsxCellReference(edit.destination || range.startCell);
  const raw = [];
  let fieldCount = 0;
  for (let row = range.start.row; row <= range.end.row; row += 1) {
    const ref = address(row, range.start.column);
    let tokens;
    const text=String(cellValue(value(ref))??'');
    try { tokens = fixed?fixed(text):tokenize(text, delimiter, qualifier, edit.collapse === true) }
    catch (error) { throw new Error(ref + ' · ' + error.message) }
    if(tokens.length*(range.end.row-range.start.row+1)>limit)throw new RangeError('Too many split fields');
    raw.push({ ref, tokens });
    fieldCount = Math.max(fieldCount, tokens.length);
  }
  const types = Array.from({length:fieldCount}, (_, index) => edit.columns?.[index] ?? 'text');
  if (types.some(type => !supportedTypes.has(type))) throw new Error('Unknown XLSX text-to-columns column type');
  const outputIndexes = types.flatMap((type, index) => type === 'skip' ? [] : [index]);
  const rowCount = raw.length;
  if (!outputIndexes.length) throw new Error('Select at least one destination column');
  const widthOutput = outputIndexes.length;
  if (target.row + rowCount - 1 > MAX_XLSX_ROW || target.column + widthOutput - 1 > MAX_XLSX_COLUMN
      || rowCount * widthOutput > limit) throw new RangeError('XLSX text-to-columns output exceeds the worksheet or operation size');
  const collisions = [];
  const rows = raw.map(({ref,tokens}, row) => {
    const fields = outputIndexes.map((index, column) => {
      const slot = address(target.row + row, target.column + column);
      const previous = cells.get(slot);
      const sourceColumn = target.column + column === range.start.column
        && target.row + row >= range.start.row && target.row + row <= range.end.row;
      if (!sourceColumn && (previous?.formula || previous?.content && previous.content.kind !== 'blank')) collisions.push(slot);
      try { return { cell:slot, token:tokens[index] ?? '', content: splitContent(tokens[index] ?? '', types[index]) } }
      catch (error) { throw new Error(ref + ' · ' + slot + ' · ' + error.message) }
    });
    return { ref, fields };
  });
  return { sheet, range, rows, collisions, types, outputIndexes, destination: address(target.row,target.column) };
}

function tokenize(value, delimiter, qualifier, collapse) {
  const characters = Array.from(value);
  const tokens = [];
  let current = '';
  let quoted = false;
  let closed = false;
  for (let cursor = 0; cursor < characters.length; cursor += 1) {
    const character = characters[cursor];
    if (quoted) {
      if (character === qualifier) {
        if (characters[cursor + 1] === qualifier) { current += character; cursor += 1; }
        else { quoted = false; closed = true; }
      } else current += character;
      continue;
    }
    if (character === delimiter) {
      tokens.push(current);
      current = '';
      closed = false;
      while (collapse && characters[cursor + 1] === delimiter) cursor += 1;
      continue;
    }
    if (closed || /[\r\n]/u.test(character)) throw new Error('Unexpected content after a quoted field or unquoted line break');
    if (character === qualifier && current === '') quoted = true;
    else current += character;
  }
  if (quoted) throw new Error('Unclosed quote');
  tokens.push(current);
  return tokens;
}

export function splitContent(token, type) {
  if (token === '') return { kind:'blank' };
  const numeric = token.trim();
  const isNumber = /^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/iu.test(numeric) && Number.isFinite(Number(numeric));
  if (type === 'number' || type === 'auto' && isNumber && !/^[-+]?0\d/u.test(numeric)) {
    if (!isNumber) throw new Error('Value is not a number');
    return { kind:'number', value:Number(numeric) };
  }
  if (type === 'logical' || type === 'auto' && /^(?:true|false)$/iu.test(numeric)) {
    if (!/^(?:true|false)$/iu.test(numeric)) throw new Error('Value is not TRUE or FALSE');
    return { kind:'boolean', value: /^true$/iu.test(numeric) };
  }
  if (type === 'date') {
    if (!/^\d{4}-\d\d-\d\d$/u.test(numeric)) throw new Error('Date must use YYYY-MM-DD');
    const iso = numeric + 'T00:00:00.000Z';
    const date = new Date(iso);
    if (!Number.isFinite(date.getTime()) || date.toISOString() !== iso) throw new Error('Date is invalid');
    return { kind:'date', iso };
  }
  return { kind:'inlineString', value:{kind:'plain',text:token} };
}

function cellValue(value) {
  return value.kind === 'error' ? value.code : value.kind === 'blank' ? null : value.value;
}

function identity(value, caseSensitive) {
  if (value.kind === 'blank' || value.kind === 'text' && value.value === '') return ['blank'];
  const result = cellValue(value);
  return [value.kind, value.kind === 'text' && !caseSensitive ? result.toLocaleLowerCase('und') : result];
}

export function planDuplicateRows(ast, edit) {
  const { sheet, range, width, value } = dataToolContext(ast, edit);
  const columns = edit.columns ?? Array.from({length:width}, (_, index) => index + 1);
  if (!Array.isArray(columns) || !columns.length || columns.some(column => !Number.isSafeInteger(column) || column < 1 || column > width)
      || columns.length !== new Set(columns).size) throw new RangeError(`XLSX duplicate columns must be unique and within 1:${width}`);
  const first = range.start.row + Number(edit.hasHeader === true);
  const groups = new Map();
  for (let row = first; row <= range.end.row; row += 1) {
    const entries = columns.map(column => value(address(row,range.start.column + column - 1)));
    const key = JSON.stringify(entries.map(entry => identity(entry,edit.caseSensitive)));
    const group = groups.get(key);
    if (group) group.rows.push(row);
    else groups.set(key,{ values:entries.map(cellValue), rows:[row] });
  }
  const retained = [...groups.values()].map(group => group.rows[0]);
  const duplicates = [...groups.values()].filter(group => group.rows.length > 1);
  return { sheet, range, first, retained, duplicates, columns,
    headers:Array.from({length:width}, (_, i) => cellValue(value(address(range.start.row,range.start.column+i)))) };
}

export function inspectDuplicateCells(ast, edit) {
  const { range, value } = dataToolContext(ast, edit);
  const groups = new Map();
  for (let row = range.start.row; row <= range.end.row; row += 1) {
    for (let column = range.start.column; column <= range.end.column; column += 1) {
      const cell = address(row,column);
      const content = value(cell);
      const key = identity(content,edit.caseSensitive);
      if (key[0] === 'blank' && edit.includeBlank === false) continue;
      const fingerprint = JSON.stringify(key);
      const group = groups.get(fingerprint);
      if (group) group.cells.push(cell);
      else groups.set(fingerprint,{ value:cellValue(content), kind:key[0], cells:[cell] });
    }
  }
  return [...groups.values()].filter(group => group.cells.length > 1);
}

export function readXlsxDataTool(ast, request) {
  const { view, ...edit } = request;
  if (view === 'duplicateCells') {
    const groups = inspectDuplicateCells(ast, edit);
    return { total:groups.length, groups:groups.slice(0,120).map(({cells,...group}) => ({...group, cells:cells.slice(0,400), count:cells.length})) };
  }
  if (view === 'duplicateRows') {
    const { duplicates,retained,columns,headers } = planDuplicateRows(ast, edit);
    return { retained:retained.length, removed:duplicates.reduce((total, group)=>total+group.rows.length-1,0),
      groups:duplicates.slice(0,120),columns,headers };
  }
  const { rows, types, outputIndexes, collisions, destination } = planTextToColumns(ast, edit);
  return { types, outputIndexes, destination, rowCount:rows.length, collisionCount:collisions.length, collisions:collisions.slice(0,100),
    rows:rows.slice(0,80).map(({ref,fields}) => ({ref, fields:fields.map(({cell, token, content}) => ({
      cell, token, type:content.kind, value:content.kind === 'inlineString' ? content.value.text : content.value ?? content.iso ?? null,
    }))})) };
}
