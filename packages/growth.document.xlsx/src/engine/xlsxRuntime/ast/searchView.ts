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
import { isObject } from '@mokrew/contracts/field-values';
import { isList } from '../spreadsheet/array.js';
import type { DocumentFields } from '@mokrew/contracts/document-engine';
import { sheetAddress, sheetCellWritable, sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';
import type { SheetProtectionRanges } from '@mokrew/document/sheet-layout';
import { diagnoseXlsxFormula } from '../spreadsheet/formulaLanguage.js';

type Address = { row: number; column: number };
type GridCell = Address & { ref: string; value?: unknown; rawValue?: unknown; formula?: string; formulaBarValue?: string;
  style?: DocumentFields; styleId?: string | number };
type Row = { index: number; cells: readonly GridCell[] };
type Text = { kind?: string; text?: string; phoneticRuns?: readonly unknown[] };
type Cell = { reference: string; formula?: {kind:string}; formulaMembership?: unknown; phonetic?: boolean; metadata?: unknown;
  content?: import('../spreadsheet/calculationTypes.js').CellContent };
type Worksheet = { cells: readonly Cell[]; opaqueSource?: boolean; protection?: {sheet?:boolean}; protectedRanges?: SheetProtectionRanges;
  cellPresentations?: ReadonlyMap<string, { effectiveStyleIndex: number }> };
type View = {
  outline: { id: string; name: string; state?: string; kind?: string; review?: { classicComments?: { ref: string; text: string; author?: string }[];
    conversations?: { reference?: string; messages: { text: string }[] }[] } };
  byIndex: Map<number, Row>;
  rows: readonly Row[];
};
type Hit = { sheet: string; name: string; ref: string; text: string; formula: boolean;
  replacement?: string; issue?: 'protected' | 'formula-syntax' | 'unsupported' | 'unchanged'; command?: DocumentFields };
const limit = 250;

function addressInRange(cell: Address, range: NonNullable<ReturnType<typeof sheetRange>>): boolean {
  return cell.row >= range.start.row && cell.row <= range.end.row && cell.column >= range.start.column && cell.column <= range.end.column;
}

export function searchXlsxWorkbook(views: ReadonlyMap<string, View>, worksheets: ReadonlyMap<string, Worksheet>,
  sharedStrings: readonly Text[], request: DocumentFields) {
  const query = typeof request.query === 'string' ? request.query : '';
  const replacement = typeof request.replacement === 'string' && query ? request.replacement : undefined;
  const formatCode=request.replacementFormat;
  const replaceStyle=formatCode==='bold'||formatCode==='italic'?{font:{[formatCode]:true}}:
    formatCode==='underline'?{font:{underline:'single'}}:formatCode==='0.00'||formatCode==='0%'?{numberFormat:formatCode}:undefined;
  const queryMode = request.queryMode === 'formula' || request.queryMode === 'annotation' ? request.queryMode : 'value';
  const escape=(text:string)=>text.replace(/[.*+?^${}()|[\]\\]/gu, '\\$&');
  const needle=Array.from(query,char=>{
    if (request.matchWidth===true) return escape(char);
    if (char===' '||char==='　') return '[ 　]';
    const point=char.codePointAt(0)??0;
    const half=point>=0xff01&&point<=0xff5e?point-0xfee0:point;
    return half>=33&&half<=126?'(?:'+escape(String.fromCharCode(half))+'|'+String.fromCharCode(half+0xfee0)+')':escape(char);
  }).join('');
  const flags = request.matchCase === true ? 'gu' : 'giu';
  const pattern = new RegExp(request.wholeCell === true ? '^(?:'+needle+')(?![\\s\\S])' : needle, flags);
  const start = typeof request.sheet === 'string' ? views.get(request.sheet) : undefined;
  if (request.sheet !== undefined && (!start || start.outline.state === 'hidden' || start.outline.state === 'veryHidden')) {
    throw new Error('找不到查找范围内的可见工作表。');
  }
  const ranges = isList(request.ranges) ? request.ranges.map(range => typeof range === 'string' ? sheetRange(range) : undefined) : [];
  if (ranges.some(range => !range || !start || range.sheet && range.sheet.toLowerCase() !== start.outline.name.toLowerCase())) {
    throw new Error('请输入当前工作表内有效的查找选区。');
  }
  const within = (address: Address) => !ranges.length || ranges.some(range => range && addressInRange(address, range));
  const format = isObject(request.formatSample) ? request.formatSample : undefined;
  let sampleStyle: number | undefined;
  if (format) {
    const sample = typeof format.sheet==='string' && views.get(format.sheet);
    const address = typeof format.cell === 'string' && sheetAddress(format.cell);
    if (!sample || !address || sample.outline.state === 'hidden' || sample.outline.state === 'veryHidden') {
      throw new Error('请输入有效的格式示例单元格。');
    }
    const cell = sample.byIndex.get(address.row)?.cells.find(cell => cell.column === address.column);
    const ref = sheetColumn(address.column)+address.row;
    sampleStyle = worksheets.get(sample.outline.id)?.cellPresentations?.get(ref)?.effectiveStyleIndex ?? Number(cell?.styleId ?? 0);
  }
  const matches: Hit[] = [];
  const columns=request.order==='columns';
  const seek = isObject(request.seek) ? request.seek : undefined;
  const direction=seek?.direction===-1?-1:1;
  const sheetOrder=new Map([...views.keys()].map((id,index)=>[id,index]));
  const compare=(a:{sheet:string;ref:string},b:{sheet:string;ref:string})=>{
    const one=sheetAddress(a.ref),two=sheetAddress(b.ref);
    if (!one || !two) throw new Error('Invalid worksheet search result reference');
    return direction*(((sheetOrder.get(a.sheet)??0)-(sheetOrder.get(b.sheet)??0))||
      (columns?one.column-two.column||one.row-two.row:one.row-two.row||one.column-two.column));
  };
  const origin=typeof seek?.sheet==='string' && sheetOrder.has(seek.sheet) && typeof seek.ref==='string' && sheetAddress(seek.ref)?
    {sheet:seek.sheet,ref:seek.ref}:undefined;
  let best:Hit|undefined;
  let edge:Hit|undefined;
  const record=(hit:Hit)=>{
    if(!seek){matches.push(hit);return}
    if(!edge||compare(hit,edge)<0)edge=hit;
    if((!origin||compare(hit,origin)>0)&&(!best||compare(hit,best)<0))best=hit;
  };
  if (!query && sampleStyle === undefined) return { matches, truncated: false };
  for (const { outline, rows } of start ? [start] : views.values()) {
    if (outline.state === 'hidden' || outline.state === 'veryHidden') continue;
    const worksheet = worksheets.get(outline.id);
    if (queryMode === 'annotation') {
      const conversations = outline.review?.conversations ?? [];
      const threaded = new Set(conversations.map(item => item.reference));
      const add = (ref: string, text: string) => {
        const address = sheetAddress(ref);
        if (address && within(address) && text.search(pattern) >= 0) record({
          sheet: outline.id, name: outline.name, ref, text, formula: false,
        });
      };
      for (const item of outline.review?.classicComments ?? []) {
        if (item.author?.startsWith('tc=') && threaded.has(item.ref)) continue;
        add(item.ref,item.text);
        if (matches.length > limit) break;
      }
      if (matches.length <= limit) for (const item of conversations) {
        if (item.reference) add(item.reference,item.messages.map(message => message.text).join('\n'));
        if (matches.length > limit) break;
      }
      if (matches.length > limit) break;
      continue;
    }
    if (outline.kind && outline.kind !== 'worksheet') continue;
    const native = replacement === undefined && !replaceStyle ? undefined : new Map(worksheet?.cells.map(cell => [cell.reference,cell]));
    const ordered=columns&&!seek?[{cells:rows.flatMap(row=>row.cells).sort((a,b)=>a.column-b.column||a.row-b.row)}]:rows;
    for (const row of ordered) {
      for (const cell of row.cells) {
        if (!within(cell)) continue;
        const style = worksheet?.cellPresentations?.get(cell.ref)?.effectiveStyleIndex ?? Number(cell.styleId ?? 0);
        if (sampleStyle !== undefined && style !== sampleStyle) continue;
        const formula = typeof cell.formula === 'string';
        if (queryMode === 'formula' && !formula) continue;
        const text = String((queryMode === 'formula' ? cell.formulaBarValue : cell.value) ?? '');
        if (query && text.search(pattern) < 0) continue;
        const hit: Hit = { sheet: outline.id, name: outline.name, ref: cell.ref, text, formula };
        const source = native?.get(cell.ref);
        if (replacement !== undefined || replaceStyle && (format || query)) {
          const next = replacement === undefined ? text : text.replace(pattern, () => replacement);
          hit.replacement = next;
          if (next === text && !replaceStyle) hit.issue = 'unchanged';
          else if (!sheetCellWritable(worksheet?.protection?.sheet === true, worksheet?.protectedRanges ?? [],
            cell.row, cell.column, cell.style?.locked !== false)) hit.issue = 'protected';
          else if (!source || worksheet?.opaqueSource || source.formulaMembership || source.metadata) hit.issue = 'unsupported';
          else if (next===text && replaceStyle) {
            hit.command={kind:'sheet.setRangeStyle',sheetId:hit.sheet,range:hit.ref,style:replaceStyle};
          } else {
            installReplacement(hit, source, cell, sharedStrings, next, queryMode);
            if (hit.command && replaceStyle) hit.command={kind:'document.batch',commands:[hit.command,
              {kind:'sheet.setRangeStyle',sheetId:hit.sheet,range:hit.ref,style:replaceStyle}]};
          }
        }
        record(hit);
        if (matches.length > limit) break;
      }
      if (matches.length > limit) break;
    }
    if (matches.length > limit) break;
  }
  if(seek){
    const hit=best??edge;
    return {matches:hit?[hit]:[],truncated:false,wrapped:!!edge&&!best};
  }
  return { matches: matches.slice(0,limit), truncated: matches.length > limit };
}

function installReplacement(hit: Hit, source: Cell, cell: GridCell, strings: readonly Text[], next: string, mode: string): void {
  const command = { kind: 'sheet.setCell', sheet: hit.sheet, cell: hit.ref };
  const content = source.content;
  if (mode === 'formula') {
    if (source.formula?.kind !== 'normal') { hit.issue = 'unsupported'; return }
    if (!next.startsWith('=') || !diagnoseXlsxFormula(next.slice(1)).valid) { hit.issue = 'formula-syntax'; return }
    const cached = content?.kind==='number' || content?.kind==='boolean' ? content.value : '';
    hit.command = { ...command, value: cached, formula: { kind: 'normal', text: next.slice(1) } };
    return;
  }
  if (hit.formula) { hit.issue = 'unsupported'; return }
  const text = content?.kind === 'inlineString' ? content.value
    : content?.kind === 'sharedString' && content.index !== undefined ? strings[content.index] : undefined;
  if (text?.kind === 'plain' && !text.phoneticRuns?.length && !source.phonetic) {
    hit.command = { ...command, value: next };
    return;
  }
  if (content?.kind === 'number' && String(cell.rawValue ?? '') === hit.text
      && /^-?(?:0|[1-9]\d*)(?:\.\d+)?(?:[Ee][+-]?\d+)?$/u.test(next) && Number.isFinite(Number(next))) {
    hit.command = { ...command, value: Number(next) };
    return;
  }
  hit.issue = 'unsupported';
}
