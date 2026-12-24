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
import { itemAt } from '@mokrew/contracts/field-values';
import type {
  CalculationContext, SpreadsheetDataToolView,
  SpreadsheetSnapshot, ToolCell,
} from '../spreadsheet/spreadsheetTypes.js';
import type { XlsxCellReference } from '@mokrew/document/opc/ooxml/index';
import { duplicateKey } from './duplicateRules.js';
import { selectionRemovalPlan } from './validationView.js';
import { calculateXlsxModel } from '../spreadsheet/formulaCalculation.js';
import { parseXlsxFormula, visitXlsxFormula } from '../spreadsheet/formulaLanguage.js';
import { formattedXlsxValue, scalarValue } from './cellDisplay.js';
import { assertXlsxPasteValues } from './foreignClipboard.js';
import { delimitedTarget } from './delimitedTarget.js';
import { xlsxDateTimeToSerial } from '../spreadsheet/dateSerial.js';
import { formatXlsxCellReference, parseXlsxCellRangeReference, parseXlsxCellReference, MAX_XLSX_COLUMN, MAX_XLSX_ROW } from '../spreadsheet/cellReference.js';

import {isList} from '../spreadsheet/array.js';
import type { FormulaValue } from '../spreadsheet/calculationTypes.js';
export type RangeInput = {kind?:string;sheetId?:string;range?:string};
export type SplitInput = RangeInput & {
  delimiter?:string;delimiters?:readonly string[];breaks?:readonly number[];smart?:Parameters<typeof smartSplitter>[0];qualifier?:string;
  columns?:readonly string[];dateOrders?:readonly string[];joinAfter?:readonly number[];collapse?:boolean;destination?:string;
  defaultType?:string;allowLineBreaks?:boolean;trailingMinus?:boolean;reviewFormatted?:boolean;detectDates?:boolean;
  targetDigest?:string;allowOverwrite?:boolean;
};
export type DuplicateRows = RangeInput & {tableId?:string;columns?:readonly number[];caseSensitive?:boolean;hasHeader?:boolean};
type DuplicateCells = RangeInput & {includeBlank?:boolean;caseSensitive?:boolean;action?:string;exact?:boolean;english?:boolean};
type DataRequest =
  | ({view?:'textToColumns';previewSource?:boolean}&SplitInput)
  | ({view:'duplicateRows'}&DuplicateRows)
  | ({view:'duplicateCells'}&DuplicateCells)
  | ({view:'delimitedTarget'}&Parameters<typeof delimitedTarget>[1]);
type SplitValue = {kind:'blank'} | {kind:'date';iso:string} | {kind:'number';value:number} |
  {kind:'inlineString';value:{kind:'plain';text:string}} | {kind:'boolean';value:boolean};
const limit = 1_000_000;
const address = (row: number, column: number) => formatXlsxCellReference({ row, column });
const supportedTypes = new Set(['auto', 'text', 'number', 'date', 'logical', 'skip']);

export function dataToolContext(ast: Pick<SpreadsheetDataToolView,'workbook'|'worksheets'> & Partial<Pick<SpreadsheetDataToolView,'sharedStrings'>>, edit: RangeInput) {
  if(typeof edit.sheetId!=='string' || typeof edit.range!=='string')throw new Error('Select a valid worksheet range');
  const sheet = ast.worksheets.get(edit.sheetId);
  if (!sheet || sheet.opaqueSource) throw new Error(`XLSX worksheet is unavailable: ${edit.sheetId}`);
  const owner=sheet.id;
  const range = parseXlsxCellRangeReference(edit.range);
  const width = range.end.column - range.start.column + 1;
  const height = range.end.row - range.start.row + 1;
  if (width * height > limit) throw new RangeError(`XLSX data tool range exceeds ${limit} cells`);
  const cells = new Map(sheet.cells.map((cell: ToolCell) => [cell.reference, cell]));
  let calculation: ReturnType<typeof calculateXlsxModel>|undefined;
  function value(ref: string): FormulaValue {
    const cell = cells.get(ref) ;
    if (!cell?.content && !cell?.formula) return { kind: 'blank' };
    calculation ??= calculateXlsxModel(ast.workbook, ast.worksheets, ast.sharedStrings ?? [], { references: [] });
    return calculation.readAt(owner, ref);
  }
  return { sheet, range, cells, width, height, value };
}

import {fixedWidthColumns} from './columnBreaks.js';
import {smartSplitter} from './smartSplit.js';

export function planTextToColumns(ast: SpreadsheetDataToolView, edit: SplitInput, formulaEnvironment?: CalculationContext) {
  const { sheet, range, cells, width } = dataToolContext(ast, edit);
  if (width !== 1) throw new Error('XLSX text-to-columns source must contain exactly one column');
  assertXlsxPasteValues(ast,sheet.id,range,formulaEnvironment);
  if (edit.columns!==undefined && (!isList(edit.columns) || edit.columns.some(type=>!supportedTypes.has(type))))
    throw new Error('Unknown XLSX text-to-columns column type');
  if (edit.collapse!==undefined && typeof edit.collapse!=='boolean') throw new TypeError('Invalid delimiter collapse option');
  const fixed = edit.smart!==undefined?smartSplitter(edit.smart):edit.breaks===undefined?undefined:fixedWidthColumns(edit.breaks);
  const qualifier = edit.qualifier === 'none' ? undefined : (edit.qualifier ?? '"');
  const delimiters = edit.delimiters ?? [edit.delimiter];
  if (!fixed && (!isList(delimiters) || delimiters.length>64 || !delimiters.length ||
      delimiters.some(c=>typeof c!=='string'||Array.from(c).length!==1||(edit.allowLineBreaks?c==='\r':/[\r\n]/u.test(c))||c===qualifier)
      || qualifier !== undefined && !['"', "'"].includes(qualifier))) {
    throw new TypeError('Invalid XLSX field delimiter or qualifier');
  }
  const separators = fixed ? undefined : new Set(delimiters);
  if(edit.defaultType!==undefined&&!['auto','text'].includes(edit.defaultType))
    throw new TypeError('Invalid default split column type');
  for(const key of ['detectDates','trailingMinus','reviewFormatted','allowLineBreaks'] as const)
    if(edit[key]!==undefined&&typeof edit[key]!=='boolean')throw new TypeError('Invalid split option '+key);
  if(edit.dateOrders!==undefined&&(!isList(edit.dateOrders)||edit.dateOrders.length>MAX_XLSX_COLUMN||
      edit.dateOrders.some(order=>!['YMD','YDM','MDY','MYD','DMY','DYM'].includes(order))))
    throw new TypeError('Invalid XLSX split date order');
  if(edit.joinAfter!==undefined&&(!isList(edit.joinAfter)||edit.joinAfter.length>16383||
      edit.joinAfter.some(n=>!Number.isSafeInteger(n)||n<1||n>16383)||fixed||delimiters.length!==1))
    throw new Error('Invalid joined delimiters');
  const joined=new Set(edit.joinAfter);
  const target = parseXlsxCellReference(edit.destination || range.startCell);
  const raw: { ref: string; tokens: string[]; }[] = [];
  let fieldCount = 0;
  for (let row = range.start.row; row <= range.end.row; row += 1) {
    const ref = address(row, range.start.column);
    let tokens: string[];
    const cell=cells.get(ref);
    const text=cell?String(scalarValue(cell,ast.sharedStrings)??''):'';
    try {
      // In the wizard, a row without the selected separator is a single field.
      // A quoted comma list must remain readable while only Tab is selected.
      tokens=fixed?fixed(text):edit.delimiters&&!delimiters.some((c)=>c!==undefined && text.includes(c))
        ? [text] : tokenize(text,separators,qualifier,edit.collapse===true);
    }
    catch (error) { throw new Error(ref + ' · ' + (error instanceof Error ? error.message : String(error))) }
    if(joined.size)tokens=tokens.reduce<string[]>((output,part,i)=>{
      if(joined.has(i))output[output.length-1]+=delimiters[0]+part;
      else output.push(part);
      return output;
    },[]);
    if(tokens.length*(range.end.row-range.start.row+1)>limit)throw new RangeError('Too many split fields');
    raw.push({ ref, tokens });
    fieldCount = Math.max(fieldCount, tokens.length);
  }
  const types = Array.from({length:fieldCount}, (_, index) => edit.columns?.[index] ?? (edit.defaultType==='auto'?'auto':'text'));
  const outputIndexes = types.flatMap((type, index) => type === 'skip' ? [] : [index]);
  const rowCount = raw.length;
  if (!outputIndexes.length) throw new Error('Select at least one destination column');
  const widthOutput = outputIndexes.length;
  if (target.row + rowCount - 1 > MAX_XLSX_ROW || target.column + widthOutput - 1 > MAX_XLSX_COLUMN
      || rowCount * widthOutput > limit) throw new RangeError('XLSX text-to-columns output exceeds the worksheet or operation size');
  const destination=address(target.row,target.column);
  const review=delimitedTarget(ast,{sheetId:sheet.id,startCell:destination,rowCount,columnCount:widthOutput},
    {inPlace:destination===range.startCell,input:[range.reference,types,raw,edit.dateOrders,edit.trailingMinus,edit.detectDates]});
  let hasFormattedTarget=false;
  const rows = raw.map(({ref,tokens}, row) => {
    const fields = outputIndexes.map((index, column) => {
      const slot = address(target.row + row, target.column + column);
      const token=tokens[index] ?? '';
      try {
        const type=itemAt(types, index),dateSystem=ast.workbook.properties.dateSystem;
        const existing=cells.get(slot) ;
        if(edit.reviewFormatted&&existing?.styleIndex&&slot!==ref)hasFormattedTarget=true;
        let value=type==='date'&&token&&edit.dateOrders?.[index]?orderedDate(token,edit.dateOrders[index]):token;
        if(edit.trailingMinus&&(type==='number'||type==='auto')&&/^\s*\d+(?:\.\d+)?-\s*$/u.test(value))
          value='-'+value.trim().slice(0,-1);
        if(edit.detectDates&&type==='auto'){
          const match=/^(\d{4})([-/.])(\d{1,2})\2(\d{1,2})$/u.exec(value.trim());
          if(match){
            try{
              const serial=xlsxDateTimeToSerial({year:+itemAt(match,1),month:+itemAt(match,3),day:+itemAt(match,4)},dateSystem);
              return {cell:slot,token,content:{kind:'number' as const,value:serial},date:true};
            }catch{ /* An unrecognized calendar date stays text in General. */ }
          }
        }
        return {cell:slot,token,content:splitContent(value,type,dateSystem)};
      }
      catch (error) { throw new Error(ref + ' · ' + slot + ' · ' + (error instanceof Error ? error.message : String(error))) }
    });
    return { ref, fields };
  });
  const dateRanges: string[]=[],textRanges: string[]=[];
  for (const [column,index] of outputIndexes.entries()) {
    // A column explicitly set to Text must remain text on later edits.
    // Don't reformat implicit string columns in older agent commands.
    if (edit.columns?.[index]==='text') {
      const first=itemAt(itemAt(rows, 0).fields, column).cell,last=itemAt(itemAt(rows,rows.length-1).fields, column).cell;
      textRanges.push(first===last?first:first+':'+last);
    }
    if (types[index]!=='date'&&!(edit.detectDates&&types[index]==='auto')) continue;
    let first: string | undefined;
    for (let row=0;row<=rows.length;row++) {
      const field=rows[row]?.fields[column];
      if(field&&field.content.kind!=='blank'&&(field.date||types[index]==='date')){first??=field.cell;continue}
      if(first){
        const last=itemAt(itemAt(rows, row-1).fields, column).cell;
        dateRanges.push(first===last?first:first+':'+last);
        first=undefined;
      }
    }
  }
  return { sheet, range, rows, ...review, types, outputIndexes, destination, dateRanges, textRanges, hasFormattedTarget };
}

function tokenize(value: string, separators: ReadonlySet<string|undefined> | undefined, qualifier: string|undefined, collapse: boolean) {
  const characters = Array.from(value);
  const tokens: string[] = [];
  let current = '';
  let quoted = false;
  let closed = false;
  for (let cursor = 0; cursor < characters.length; cursor += 1) {
    const character = itemAt(characters, cursor);
    if (quoted) {
      if (character === qualifier) {
        if (characters[cursor + 1] === qualifier) { current += character; cursor += 1; }
        else { quoted = false; closed = true; }
      } else current += character;
      continue;
    }
    if (separators?.has(character)) {
      tokens.push(current);
      current = '';
      closed = false;
      while (collapse && separators?.has(characters[cursor + 1])) cursor += 1;
      continue;
    }
    if (closed || /[\r\n]/u.test(character)) throw new Error('Unexpected content after a quoted field or unquoted line break');
    if (character === qualifier && current === '') quoted = true;
    else current += character;
  }
  if (quoted) throw new Error('Unclosed quote');
  tokens.push(current);
  return tokens.map(token=>token.replace(/\r\n?/gu,'\n'));
}

function orderedDate(token: string, order: string) {
  const text=token.trim();
  const match=/^(\d{1,4})([-/.])(\d{1,4})\2(\d{1,4})$/u.exec(text);
  let parts: (string | undefined)[];
  if(match)parts=[match[1],match[3],match[4]];
  else if(/^\d{8}$/u.test(text)) {
    let pos=0;
    parts=Array.from(order,c=>{const start=pos;pos+=c==='Y'?4:2;return text.slice(start,pos)});
  }else throw new Error('Invalid split date for '+order);
  const [y,m,d]=Array.from('YMD',c=>parts[order.indexOf(c)]);
  if(!y||!m||!d||y.length!==4||m.length>2||d.length>2)throw new Error('Invalid split date for '+order);
  return [y,m,d].join('-');
}

export function splitContent(token: string, type: string, dateSystem: '1900' | '1904' | 'strict1900' | undefined=undefined):SplitValue {
  if (token === '') return { kind:'blank' };
  const numeric = token.trim();
  const isNumber = /^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/iu.test(numeric) && Number.isFinite(Number(numeric));
  const preserveDigits = dateSystem && itemAt(numeric.split(/[eE]/u), 0).replace(/\D/gu,'').replace(/^0+/u,'').length>15;
  if (type === 'number' || type === 'auto' && isNumber && !preserveDigits && !/^[-+]?0\d/u.test(numeric)) {
    if (!isNumber) throw new Error('Value is not a number');
    return { kind:'number', value:Number(numeric) };
  }
  if (type === 'logical' || type === 'auto' && /^(?:true|false)$/iu.test(numeric)) {
    if (dateSystem && /^[01]$/u.test(numeric)) return {kind:'boolean',value:numeric==='1'};
    if (!/^(?:true|false)$/iu.test(numeric)) throw new Error('Value is not TRUE or FALSE');
    return { kind:'boolean', value: /^true$/iu.test(numeric) };
  }
  if (type === 'date') {
    if(dateSystem) {
      const match=/^(\d{4})([-/.])(\d{1,2})\2(\d{1,2})$/u.exec(numeric);
      if(!match)throw new Error('Date must use year, month, day');
      const year=Number(match[1]),month=Number(match[3]),day=Number(match[4]);
      const serial=xlsxDateTimeToSerial({year,month,day},dateSystem);
      if(dateSystem==='1900'&&serial===60)return {kind:'number',value:serial};
      return {kind:'date',iso:match[1]+'-'+itemAt(match,3).padStart(2,'0')+'-'+itemAt(match,4).padStart(2,'0')+'T00:00:00.000Z'};
    }
    if (!/^\d{4}-\d\d-\d\d$/u.test(numeric)) throw new Error('Date must use YYYY-MM-DD');
    const iso = numeric + 'T00:00:00.000Z';
    const date = new Date(iso);
    if (!Number.isFinite(date.getTime()) || date.toISOString() !== iso) throw new Error('Date is invalid');
    return { kind:'date', iso };
  }
  return { kind:'inlineString', value:{kind:'plain',text:token} };
}

function cellValue(value: FormulaValue) {
  return value.kind === 'error' ? value.code : value.kind === 'blank' ? null : value.value;
}

function identity(value: FormulaValue, caseSensitive?: boolean) {
  if (value.kind === 'blank' || value.kind === 'text' && value.value === '') return ['blank'] as const;
  const result = cellValue(value);
  return [value.kind, value.kind === 'text' && !caseSensitive ? value.value.toLocaleLowerCase('und') : result] as const;
}

export function containsSubtotal(cell: ToolCell|undefined) {
  const text = cell?.formula?.text;
  if (!text || !/\bSUBTOTAL\s*\(/iu.test(text)) return false;
  let found = false;
  visitXlsxFormula(parseXlsxFormula(text), node => {
    if (node.kind === 'call' && node.name.toUpperCase() === 'SUBTOTAL') found = true;
    return !found;
  });
  return found;
}

export function planDuplicateRows(ast: SpreadsheetDataToolView, edit: DuplicateRows, options: {verified?:boolean;formulaEnvironment?:CalculationContext} = {}) {
  const { sheet, range, width, cells } = dataToolContext(ast, edit);
  const columns = edit.columns ?? Array.from({length:width}, (_, index) => index + 1);
  const owners=(sheet.tables??[]).filter((item)=>{
    const box=parseXlsxCellRangeReference(item.range);
    return box.start.row<=range.end.row&&box.end.row>=range.start.row&&
      box.start.column<=range.end.column&&box.end.column>=range.start.column;
  });
  const table=owners[0];
  const box=table&&parseXlsxCellRangeReference(table.range);
  const last=box&&table?box.end.row-table.totalsRowCount:range.end.row;
  const tableHeader=box&&table&&range.start.row===box.start.row&&table.headerRowCount>0;
  if(edit.tableId!==undefined && edit.tableId!==table?.id)
    throw Object.assign(new Error('选中的表格已经改变，请重新选择。'),{code:'XLSX_TABLE_DUPLICATES_RANGE'});
  if(table&&box&&(owners.length!==1||range.start.column!==box.start.column||range.end.column!==box.end.column||
    ![box.start.row,box.start.row+table.headerRowCount].includes(range.start.row)||
    ![last,box.end.row].includes(range.end.row)||(range.start.row!==box.start.row&&range.end.row!==last)))
    throw Object.assign(new Error('请选择完整表格或其全部数据行。'),{code:'XLSX_TABLE_DUPLICATES_RANGE'});
  if (!isList(columns) || !columns.length || columns.some(column => !Number.isSafeInteger(column) || column < 1 || column > width)
      || columns.length !== new Set(columns).size) throw new RangeError(`XLSX duplicate columns must be unique and within 1:${width}`);
  if (edit.caseSensitive !== undefined && typeof edit.caseSensitive !== 'boolean'
    || edit.hasHeader !== undefined && typeof edit.hasHeader !== 'boolean') throw new TypeError('Invalid XLSX duplicate options');
  // A transaction has already checked its formula sources. Preview and the
  // low-level adapter need the same check before trusting imported caches.
  if (!options.verified) assertXlsxPasteValues(ast,sheet.id,range,options.formulaEnvironment);
  const first = range.start.row + Number((edit.hasHeader??tableHeader)===true);
  const selected = (cell: XlsxCellReference) => cell.row >= first && cell.row <= last
    && cell.column >= range.start.column && cell.column <= range.end.column;
  if (sheet.rows.some((row) => row.index >= first && row.index <= last && (row.outlineLevel ?? 0) > 0)
    || sheet.cells.some((cell) => selected(cell) && containsSubtotal(cell))) {
    throw Object.assign(new Error('请先取消所选数据的分级显示和分类汇总。'), {code:'XLSX_OUTLINED_DATA'});
  }
  const groups = new Map<string,{rows:number[];values:string[]}>();
  for (let row = first; row <= last; row += 1) {
    // Compare displayed results within each scalar family. A text identifier
    // "17" stays distinct from a number 17, even if both look alike. A text
    // formula, a shared string and an inline string have the same family.
    const entries = columns.map(column => {
      const cell = cells.get(address(row,range.start.column + column - 1)) ;
      const raw = cell ? scalarValue(cell,ast.sharedStrings) : null;
      const text = cell ? formattedXlsxValue(ast,sheet,cell,raw) : '';
      const kind = raw === null || raw === '' ? 'blank' :
        cell?.content?.kind === 'error' ? 'error' : cell?.content?.kind === 'date' ? 'date' : typeof raw;
      return [kind,text] as const;
    });
    const key = JSON.stringify(edit.caseSensitive ? entries : entries.map(([kind,text]) => [kind,text.toLocaleLowerCase('und')]));
    const group = groups.get(key);
    if (group) group.rows.push(row);
    else groups.set(key,{ values:entries.map(([,text])=>text), rows:[row] });
  }
  const retained = [...groups.values()].map(group => itemAt(group.rows, 0));
  const duplicates = [...groups.values()].filter(group => group.rows.length > 1);
  if (duplicates.length) {
    if (sheet.mergedRanges?.some((merge) => {
      const box = parseXlsxCellRangeReference(merge.reference);
      return box.start.row <= range.end.row && box.end.row >= first
        && box.start.column <= range.end.column && box.end.column >= range.start.column;
    })) throw new Error('XLSX duplicate removal intersects merged cells');
    if (sheet.cells.some((cell: ToolCell) => selected(cell) && (cell.formula && cell.formula.kind !== 'normal' || cell.formulaMembership)))
      throw new Error('XLSX duplicate removal intersects a grouped formula');
  }
  return { sheet, range, first, selected, table, last, retained, duplicates, columns,
    headers:Array.from({length:width}, (_, i) => {
      const cell = cells.get(address(range.start.row,range.start.column+i));
      return cell ? scalarValue(cell,ast.sharedStrings) : null;
    }) };
}

export function inspectDuplicateCells(ast: SpreadsheetSnapshot, edit: DuplicateCells) {
  const { range, value } = dataToolContext(ast, edit);
  const groups = new Map<string,{value:ReturnType<typeof cellValue>;kind:string;cells:string[]}>();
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

// Build the same native edits for both ribbon and selection commands.
// Existing validations outside the replacement area keep their source,
// relative formulas and identity.
function duplicatePlan(ast: SpreadsheetSnapshot,edit: DuplicateCells,environment: CalculationContext) {
  const {action,exact}=edit;
  const {sheet,range}=dataToolContext(ast,edit);
  const sheetId=sheet.id;
  if(sheet.pages)throw new Error('请先完整加载工作表。');
  const ranges=[range.reference];
  const abs=(point: XlsxCellReference)=>formatXlsxCellReference(point).replace(/^([A-Z]+)(\d+)$/u,'$$$1$$$2');
  const area=abs(range.start)+(range.startCell!==range.endCell?':'+abs(range.end):'');
  const cell=range.startCell;
  const clear=(scope: string)=>selectionRemovalPlan(ast,{sheet:sheetId,ranges,scope},environment).commands;
  if(action==='clearHighlight')return {commands:clear('duplicates')};
  if(action==='clearRestriction')return {commands:clear('duplicatesAllowed')};
  if(action==='restrict'){
    const commands=clear('validation');
    return {replace:commands.length>0,commands:[...commands,{
      kind:'sheet.setDataValidation',sheetId,ranges,source:'base',type:'custom',allowBlank:true,
      showErrorMessage:true,errorStyle:'warning',formula1:'COUNTIF('+area+','+cell+')<2',
      errorTitle:edit.english?'Reject duplicate entries':'拒绝重复输入',
      error:edit.english?'This entry duplicates another cell in this range.':'当前输入的内容，与本区域的其他单元格内容重复。',
    }]};
  }
  if(action==='highlight'){
    const priority=sheet.conditionalFormattingRules.reduce((last,r)=>Math.max(last,r.priority??0),0)+1;
    const formula='AND(SUMPRODUCT(IFERROR(1*(('+area+'&"x")=('+cell+'&"x")),0))>1,NOT(ISBLANK('+cell+')))';
    return {commands:[{kind:'sheet.setConditionalFormattingRule',sheetId,ranges,priority,
      type:exact?'expression':'duplicateValues',formulas:exact?[formula]:[],stopIfTrue:false,format:{fill:'#FF9900'}}]};
  }
  if(action!=='count')throw new RangeError('Unknown duplicate operation');
  assertXlsxPasteValues(ast,sheetId,range,environment);
  const groups=new Map<string,[NonNullable<ReturnType<typeof scalarValue>>,number]>();
  for(const c of sheet.cells){
    if(c.row<range.start.row||c.row>range.end.row||c.column<range.start.column||c.column>range.end.column)continue;
    const value=scalarValue(c,ast.sharedStrings);
    if(value===null||value===undefined||value==='')continue;
    const key=exact?duplicateKey(value):JSON.stringify([typeof value,duplicateKey(value)]);
    if(key===undefined)continue;
    const item=groups.get(key);
    if(item)item[1]++;
    else groups.set(key,[value,1]);
  }
  const values=[...groups.values()].filter(row=>row[1]>1);
  return {values};
}

export function readXlsxDataTool(ast: SpreadsheetSnapshot, request: DataRequest, formulaEnvironment: CalculationContext) {
  const {view}=request;
  const edit=request;
  if (view === 'delimitedTarget') return delimitedTarget(ast,request);
  if (view === 'duplicateCells'&&request.action)return duplicatePlan(ast,request,formulaEnvironment);
  if (view === 'duplicateCells') {
    const groups = inspectDuplicateCells(ast,request);
    return { total:groups.length, groups:groups.slice(0,120).map(({cells,...group}) => ({...group, cells:cells.slice(0,400), count:cells.length})) };
  }
  if (view === 'duplicateRows') {
    const { duplicates,retained,columns,headers } = planDuplicateRows(ast, request, {formulaEnvironment});
    return { retained:retained.length, removed:duplicates.reduce((total, group)=>total+group.rows.length-1,0),
      groups:duplicates.slice(0,120),columns,headers };
  }
  if (view==='textToColumns' && request.previewSource===true) {
    const {sheet,range,cells,width,height}=dataToolContext(ast,edit);
    if(width!==1)throw new Error('XLSX text-to-columns source must contain exactly one column');
    assertXlsxPasteValues(ast,sheet.id,range,formulaEnvironment);
    const rows=Array.from({length:Math.min(height,80)},(_,i)=>{
      const ref=address(range.start.row+i,range.start.column),cell=cells.get(ref);
      return {ref,text:cell?String(scalarValue(cell,ast.sharedStrings)??''):''};
    });
    return {rows,rowCount:height};
  }
  const { rows, types, outputIndexes, collisions, destination, targetDigest, collisionCount, hasFormattedTarget } = planTextToColumns(ast, request, formulaEnvironment);
  return { types, outputIndexes, destination, rowCount:rows.length, collisionCount, collisions, targetDigest, hasFormattedTarget,
    rows:rows.slice(0,80).map(({ref,fields}) => ({ref, fields:fields.map(({cell, token, content}) => ({
      cell, token, type:content.kind, value:content.kind === 'inlineString' ? content.value.text : content.kind==='date'?content.iso:'value' in content?content.value:null,
    }))})) };
}
