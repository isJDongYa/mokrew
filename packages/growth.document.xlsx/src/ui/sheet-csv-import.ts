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
import type { SpreadsheetEdit, SingleEdit, SheetWorkbench, SheetSelection } from './sheet-workbench.js';
import { optionalField, itemAt, isList } from '@mokrew/contracts/field-values';
import { worksheetNameIssue } from '@mokrew/xlsx-shared/worksheet-name';
import { decodeBase64 } from '@mokrew/workbench/ui/values';
import { sheetAddress, sheetColumn } from '@mokrew/document/sheet-layout';
import { xlsxSerialToDateTime } from '@mokrew/xlsx-shared/date-serial';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import { parseSheetDateEntry } from './sheet-date-entry.js';

type Cell = string | number | boolean | null;
type ColumnType = 'auto' | 'text' | 'number' | 'boolean' | 'date';
type DateSystem = '1900' | '1904';
const dateFormat = 'yyyy/mm/dd';
const maxCells = 50_000;
const encodings: readonly (readonly [string, Caption])[] = [
  ['auto',['自动识别 BOM / UTF-8','Detect BOM / UTF-8']], ['utf-8',['UTF-8','UTF-8']],
  ['utf-16le',['UTF-16 LE','UTF-16 LE']], ['utf-16be',['UTF-16 BE','UTF-16 BE']],
  ['gb18030',['GB18030 / GBK','GB18030 / GBK']], ['big5',['Big5','Big5']],
  ['windows-1252',['Windows-1252','Windows-1252']], ['shift_jis',['Shift JIS','Shift JIS']],
];
const delimiters: readonly (readonly [string, Caption])[] = [
  [',',['逗号','Comma']], [';',['分号','Semicolon']], ['\t',['制表符','Tab']], ['|',['竖线','Pipe']],
];
const quotes: readonly (readonly [string, Caption])[] = [
  ['"',['双引号','Double quotes']], ["'",['单引号','Single quotes']], ['', ['无引号','No quotes']],
];
const columnTypes: readonly (readonly [ColumnType, Caption])[] = [
  ['auto',['自动','Auto']], ['text',['文本','Text']], ['number',['数值','Number']], ['boolean',['逻辑值','Boolean']],
  ['date',['日期（年/月/日）','Date (year/month/day)']],
];

export function readDelimited(source: string, delimiter: string, quote: string): string[][] {
  if(delimiter.length!==1||/[\r\n]/u.test(delimiter)||delimiter===quote||!['','"',"'"].includes(quote))
    throw new Error('Invalid delimiter or quote rule');
  if (/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/u.test(source)) throw new Error('Unsupported control character');
  const rows: string[][] = [];
  let row: string[] = [];
  let value = '';
  let inside = false;
  let closed = false;
  let width = 0;
  const cell = () => {
    if (value.length > 32_767 || row.length >= 16_384) throw new Error('Cell or row exceeds the XLSX limit');
    row.push(value.replace(/\r\n?/gu, '\n'));
    value = '';
    closed = false;
  };
  const line = () => {
    cell();
    width = Math.max(width,row.length);
    if ((rows.length+1)*width > maxCells) throw new Error('Import exceeds 50,000 cells');
    rows.push(row);
    row = [];
  };
  for (let index=0; index<source.length; index++) {
    const char = source.charAt(index);
    if (inside) {
      if (char !== quote) value += char;
      else if (source[index+1] === quote) { value += quote; index++ }
      else { inside = false; closed = true }
    } else if (char === delimiter) cell();
    else if (char === '\n' || char === '\r') {
      line();
      if (char === '\r' && source[index+1] === '\n') index++;
    } else if (char === quote && !value && !closed) inside = true;
    else if (closed || char === quote) throw new Error('Invalid quoted field at row ' + (rows.length+1));
    else value += char;
  }
  if (inside) throw new Error('Unclosed quoted field at row ' + (rows.length+1));
  if (row.length || value || closed) line();
  if (!rows.some(line => line.some(value => value.length))) throw new Error('The file has no importable values');
  return rows.map(row => Array.from({length:width},(_,index) => row[index] ?? ''));
}

export function decodeDelimited(bytes: Uint8Array, encoding: string) {
  const actual = encoding !== 'auto' ? encoding : bytes[0] === 0xff && bytes[1] === 0xfe ? 'utf-16le'
    : bytes[0] === 0xfe && bytes[1] === 0xff ? 'utf-16be' : 'utf-8';
  return new TextDecoder(actual,{fatal:true}).decode(bytes);
}

export function coerceDelimited(source: string, type: ColumnType, dateSystem: DateSystem): Cell {
  if (source === '') return null;
  if (type === 'text') return source;
  if (type === 'date') {
    const date = parseSheetDateEntry(source,'year-month-day',dateSystem);
    if (!date) throw new Error('Expected a valid year/month/day date');
    return date.value;
  }
  const normalized = source.trim();
  const numeric = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?$/u.test(normalized) && Number.isFinite(Number(normalized));
  if (type === 'number' && !numeric) throw new Error('The value is not a number');
  const digits = itemAt(normalized.split(/[Ee]/u), 0).replace(/\D/gu,'').replace(/^0+/u,'');
  if (type === 'number' || type === 'auto' && numeric && digits.length<=15 && !/^[+-]?0\d/u.test(normalized)) return Number(normalized);
  if (type === 'boolean') {
    if (/^(true|1)$/iu.test(normalized)) return true;
    if (/^(false|0)$/iu.test(normalized)) return false;
    throw new Error('The value is not TRUE or FALSE');
  }
  if (type === 'auto' && /^(true|false)$/iu.test(normalized)) return /^true$/iu.test(normalized);
  return source;
}

export function openSheetCsvImport(view: SheetWorkbench, anchor: HTMLElement, selection: SheetSelection, sheetNames: string[], locked: boolean,
  workbookDateSystem: () => DateSystem): void {
  view.file(['选择文本、CSV 或 TSV 文件','Select a text, CSV or TSV file'],anchor,['txt','csv','tsv'],async data => {
    if (data.base64.length > 7_000_000) throw new Error(view.tools.label(['CSV 文件不能超过 5 MiB','The CSV file must be at most 5 MiB']));
    const bytes = decodeBase64(data.base64);
    if (bytes.length > 5*1024*1024) throw new Error(view.tools.label(['文本文件不能超过 5 MiB','The text file must be at most 5 MiB']));
    showImport(view,bytes,data.name,selection,sheetNames,locked,workbookDateSystem);
  });
}

function showImport(view: SheetWorkbench, bytes: Uint8Array, filename: string, selection: SheetSelection, sheetNames: string[], locked: boolean,
  workbookDateSystem: () => DateSystem): void {
  const local = (caption: Caption) => view.tools.label(caption);
  const title = local(['导入文本或 CSV','Import text or CSV']);
  const dialog = element('dialog','pdf-scan-preview worksheet-csv-import');
  dialog.setAttribute('aria-label',title);
  const header = element('header');
  const heading = element('div','pdf-signatures-heading');
  heading.append(element('strong','',title),element('small','muted',filename));
  header.append(heading,button(local(['关闭','Close']),() => dialog.close(),'x'));

  function select(label: Caption, options: readonly (readonly [string,Caption])[], value: string) {
    const node = element('select');
    node.setAttribute('aria-label',local(label));
    node.append(...options.map(([key,caption]) => new Option(local(caption),key)));
    node.value = value;
    return node;
  }

  const encoding = select(['编码','Encoding'],encodings,'auto');
  const delimiter = select(['分隔符','Delimiter'],delimiters,/\.(?:tsv|txt)$/iu.test(filename) ? '\t' : ',');
  const quote = select(['引号规则','Quote rule'],quotes,'"');
  const headerRow = element('input');
  headerRow.type = 'checkbox';
  headerRow.checked = true;
  const controls = element('div','worksheet-csv-controls');
  controls.append(field(local(['编码','Encoding']),encoding),field(local(['分隔符','Delimiter']),delimiter),
    field(local(['引号规则','Quote rule']),quote),field(local(['首行作为标题','Use first row as headings']),headerRow));

  const destination = select(['导入位置','Import location'],locked
    ? [['range',['目标区域','Destination range']]] : [['range',['目标区域','Destination range']],['sheet',['新建工作表','New worksheet']]],'range');
  const cell = input(local(['起始单元格','Starting cell']),selection.cell || 'A1');
  const used = new Set(sheetNames.map(name => name.toLowerCase()));
  let serial=1;
  while (used.has(('CSV' + serial).toLowerCase())) serial++;
  const name = input(local(['新工作表名','New worksheet name']),'CSV'+serial);
  const cellField = field(local(['起始单元格','Starting cell']),cell);
  const nameField = field(local(['新工作表名','New worksheet name']),name);
  nameField.hidden = true;
  destination.addEventListener('change',() => {
    nameField.hidden = destination.value !== 'sheet';
    cellField.hidden = destination.value === 'sheet';
    showExtent();
  });
  const target = element('div','worksheet-csv-controls');
  target.append(field(local(['导入位置','Import location']),destination),cellField,nameField);

  const body = element('div','pdf-signing-body');
  const status = element('p','muted worksheet-csv-status');
  status.setAttribute('role','status');
  const extent = element('p','worksheet-csv-extent');
  extent.hidden = true;
  const review = element('p','worksheet-csv-review');
  review.setAttribute('aria-live','polite');
  const overwrite = input(local(['覆盖目标中的已有值','Overwrite existing destination values']),'','checkbox');
  const permission = field(overwrite.getAttribute('aria-label')??'',overwrite);
  permission.hidden = true;
  const preview = element('div','worksheet-csv-table');
  const actions = element('footer','pdf-signing-actions');
  const accept = textButton(local(['导入','Import']),() => void apply(),'file-input');
  actions.append(accept);
  body.append(controls,target,extent,status,review,permission,preview,actions);
  dialog.append(header,body);
  dialog.addEventListener('close',() => dialog.remove(),{once:true});
  document.body.append(dialog);
  dialog.showModal();
  let rawRows: string[][] = [];
  let types: ColumnType[] = [];
  let matrix: Cell[][] = [];
  let dateSystem = workbookDateSystem();
  let tableBody: HTMLTableSectionElement | undefined;
  let busy = false;
  let targetDigest:string|undefined;
  let generation=0;
  overwrite.addEventListener('change',()=>{
    accept.disabled=busy || !targetDigest || !overwrite.checked;
  });
  for (const control of [cell,name]) {
    control.addEventListener('input',showExtent);
    control.addEventListener('change',showExtent);
  }
  for (const control of [encoding,delimiter,quote,headerRow]) control.addEventListener('change',refresh);
  refresh();

  function showExtent(): void {
    const revision=++generation;
    targetDigest=undefined;
    overwrite.checked=false;
    permission.hidden=true;
    review.textContent='';
    accept.disabled=true;
    const newSheet = destination.value==='sheet';
    const start = newSheet ? 'A1' : cell.value.trim().toUpperCase();
    const position = sheetAddress(start);
    const lastRow = position ? position.row+matrix.length-1 : 0;
    const lastColumn = position ? position.column+types.length-1 : 0;
    extent.hidden = !position || !matrix.length || lastRow>1_048_576 || lastColumn>16_384;
    if (extent.hidden) {
      if(matrix.length)review.textContent=local(['导入区域超出工作表范围','The import extends beyond the worksheet']);
      return;
    }
    const end = sheetColumn(lastColumn)+lastRow;
    const range = (newSheet && name.value.trim() ? name.value.trim()+'!' : '')+(start===end ? start : start+':'+end);
    extent.textContent = local(['写入范围 '+range,'Destination '+range]);
    if(newSheet){accept.disabled=busy;return}
    void view.sheetData('delimitedTarget',{sheetId:selection.sheet,startCell:start,rowCount:matrix.length,columnCount:types.length})
      .then(result=>{
        if(revision!==generation||!dialog.open)return;
        if(typeof result.targetDigest!=='string')throw new Error(local(['无法确认目标范围','Cannot verify the destination']));
        targetDigest=result.targetDigest;
        const count=Number(result.collisionCount);
        if(count){
          const addresses=isList(result.collisions)?result.collisions.slice(0,10).join(', '):'';
          review.textContent=local(['将覆盖 '+count+' 个单元格','Will overwrite '+count+' cells'])+' · '+addresses;
          permission.hidden=false;
        }
        accept.disabled=busy||!!count;
      }).catch((error: unknown)=>{
        if(revision!==generation||!dialog.open)return;
        review.textContent=error instanceof Error?error.message:String(error);
      });
  }

  function refresh() {
    rawRows = [];
    matrix = [];
    showExtent();
    preview.replaceChildren();
    accept.disabled = true;
    try { rawRows = readDelimited(decodeDelimited(bytes,encoding.value),delimiter.value,quote.value) }
    catch (error) {
      status.textContent = local(['无法读取选定规则下的文件','The file could not be read with the selected options'])
        + ' · ' + (error instanceof Error ? error.message : String(error));
      return;
    }
    const table = element('table');
    const head = element('thead');
    const headings = element('tr');
    const labels = itemAt(rawRows, 0);
    types = labels.map((_label,index) => types[index] ?? 'auto');
    for (const [index,label] of labels.entries()) {
      const th = element('th');
      th.scope = 'col';
      const letter = sheetColumn(index+1);
      const type = select([letter+' 列数据类型','Column '+letter+' type'],columnTypes,itemAt(types, index));
      type.addEventListener('change',() => {
        const chosen = columnTypes.find(([key])=>key===type.value);
        if (chosen) { types[index] = chosen[0]; renderRows() }
      });
      th.append(element('div','',headerRow.checked && label ? label : letter),type);
      headings.append(th);
    }
    head.append(headings);
    tableBody = element('tbody');
    table.append(head,tableBody);
    preview.append(table);
    renderRows();
  }

  function renderRows() {
    if (!tableBody) return;
    dateSystem = workbookDateSystem();
    let location = '';
    try {
      matrix = rawRows.map((row,rowIndex) => row.map((value,columnIndex) => {
        location = sheetColumn(columnIndex+1)+(rowIndex+1);
        return coerceDelimited(value, headerRow.checked && rowIndex===0 ? 'text' : itemAt(types, columnIndex),dateSystem);
      }));
      const rows = matrix.slice(headerRow.checked?1:0,headerRow.checked?13:12);
      tableBody.replaceChildren(...rows.map(values => {
        const line = element('tr');
        line.append(...values.map((value,index) => {
          if (typeof value==='number' && types[index]==='date') {
            const date = xlsxSerialToDateTime(value,dateSystem);
            if (date.kind!=='timeOnly') {
              const display = [String(date.year).padStart(4,'0'),String(date.month).padStart(2,'0'),String(date.day).padStart(2,'0')].join('/');
              return element('td','',display);
            }
          }
          return element('td','',value===null ? '' : String(value));
        }));
        return line;
      }));
      status.textContent = local([matrix.length+' 行 × '+types.length+' 列',matrix.length+' rows × '+types.length+' columns']);
      accept.disabled = busy;
    } catch (error) {
      matrix = [];
      tableBody.replaceChildren();
      accept.disabled = true;
      status.textContent = local(['列数据类型无法转换','The value does not match the column type']) + ' · ' + location
        + ' · ' + (error instanceof Error ? error.message : String(error));
    } finally { showExtent() }
  }

  async function apply() {
    if (busy) return;
    if (dateSystem!==workbookDateSystem()) {renderRows();return}
    if (!matrix.length) return;
    const newSheet = destination.value === 'sheet';
    if(!newSheet&&(!targetDigest||!permission.hidden&&!overwrite.checked))return;
    const nameValue = name.value.trim();
    const start = newSheet ? 'A1' : cell.value.trim().toUpperCase();
    const point = sheetAddress(start);
    if (!point || point.row + matrix.length - 1 > 1_048_576 || point.column + types.length - 1 > 16_384) {
      status.textContent = local(['导入区域超出工作表范围','The import extends beyond the worksheet']);
      return;
    }
    if (newSheet && (worksheetNameIssue(nameValue) || used.has(nameValue.toLowerCase()))) {
      status.textContent = local(['请输入唯一且有效的工作表名','Enter a unique valid worksheet name']);
      return;
    }
    const write: SingleEdit = { kind:'sheet.setRange',sheet:selection.sheet,startCell:start,values:matrix,
      delimitedTarget:{...optionalField('targetDigest',targetDigest),allowOverwrite:overwrite.checked} };
    const firstDataRow = point.row + Number(headerRow.checked);
    const lastDataRow = point.row + matrix.length - 1;
    const dateRanges = firstDataRow>lastDataRow ? [] : types.flatMap((type,index) => {
      if (type!=='date') return [];
      const column = sheetColumn(point.column+index);
      return [column+firstDataRow+':'+column+lastDataRow];
    });
    const [range,...additionalRanges] = dateRanges;
    const command: SpreadsheetEdit = newSheet ? { kind:'workbook.importDelimitedSheet',name:nameValue,values:matrix,expectedColumns:types.length,
      ...(range ? {dateFormat:{ranges:dateRanges,numberFormat:dateFormat}} : {}) }
      : range ? {kind:'document.batch',commands:[write,
        {kind:'sheet.setRangeStyle',sheetId:selection.sheet,range,additionalRanges,style:{numberFormat:dateFormat}},
      ]} : write;
    busy = true;
    accept.disabled = true;
    try {
      await view.tools.dispatch(command);
      dialog.close();
    } catch (error) {
      busy=false;
      showExtent();
      status.textContent = error instanceof Error ? error.message : String(error);
    } finally { busy = false }
  }
}
