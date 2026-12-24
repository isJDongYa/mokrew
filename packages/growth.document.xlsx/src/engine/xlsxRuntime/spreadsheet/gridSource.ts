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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
// Lossless index for the flat, unstyled subset of SpreadsheetML. Every
// character is consumed by the grammar. Anything outside it, including an
// extension, style, protected range or relationship, uses the normal reader.
import { parseXlsxNumberLiteral } from '@mokrew/document/xlsx/formula-language';
import { decodeSpreadsheetText } from './spreadsheetText.js';
import { isUtf8 } from 'node:buffer';
import { parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';

import { xlsxXmlPartReader, type PartArchive } from '../opc/partTrees.js';

// Once a worksheet has an XML tree, its source bytes may no longer describe
// the active revision. Only untouched parts can use the flat grid index.
export function indexedWorksheet(entries: PartArchive, path: string, signal?: AbortSignal) {
  if (entries[xlsxXmlPartReader]?.(path)) return undefined;
  return indexedGrid(entries.get(path), signal);
}

const indexed = new WeakMap<Uint8Array, PlainGridSource | null>();
const start = /^(?:<\?xml version="1\.0"(?: encoding="UTF-8")?(?: standalone="yes")?\?>\s*)?<worksheet xmlns="http:\/\/schemas.openxmlformats.org\/spreadsheetml\/2006\/main">\s*<sheetData>/u;
const finish = /<\/sheetData>\s*(<autoFilter ref="([A-Z]{1,3}\d+:[A-Z]{1,3}\d+)"><filterColumn colId="(\d+)"><filters>((?:<filter val="-?\d+(?:\.\d+)?"\/>)+)<\/filters><\/filterColumn><\/autoFilter>)?\s*<\/worksheet>\s*$/u;
const rowOpen = /\s*<row r="([1-9]\d{0,6})"( hidden="1")?>/uy;
const rowClose = /\s*<\/row>/uy;
const cell = /\s*<c r="([A-Z]{1,3})([1-9]\d{0,6})"(?: t="(n|b|inlineStr)")?>(?:<f>([^<&]{1,8192})<\/f>)?(?:<v>([-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?)<\/v>|<is><t(?: xml:space="preserve")?>((?:[^<&\r]|&(?:amp|lt|gt|quot|apos);)*)<\/t><\/is>)<\/c>/uy;
const decode = (text:string) => text.replace(/&(?:amp|lt|gt|quot|apos);/gu,
  entity=>({'&lt;':'<','&gt;':'>','&amp;':'&','&quot;':'"','&apos;':"'"})[entity]??entity);
function column(s:string) {
  let value=0;
  for (let at=0;at<s.length;at++) value=value*26+s.charCodeAt(at)-64;
  return value;
}

// Only row-local arithmetic can be recalculated by loading a bounded set of
// rows. More complex expressions require the ordinary dependency graph.
export function rowExpression(text:string, row:number) {
  if (!/^(?:[A-Z]{1,3}[1-9]\d*|\d+)(?:[+*-](?:[A-Z]{1,3}[1-9]\d*|\d+))*$/u.test(text)) return false;
  for (const ref of text.matchAll(/([A-Z]{1,3})(\d+)/gu))
    if (!ref[1] || Number(ref[2]) !== row || column(ref[1])>16384) return false;
  return true;
}
// A single terminal range total or a direct cross-sheet reading can be
// scheduled after independent row blocks. Other graphs use the full parser.
export function terminalExpression(text:string,row:number) {
  const sum=/^SUM\(([A-Z]{1,3})([1-9]\d{0,6}):\1([1-9]\d{0,6})\)$/u.exec(text);
  if(sum?.[1] && sum[2] && sum[3] && Number(sum[2])<=Number(sum[3]) && Number(sum[3])<row && column(sum[1])<=16384)
    return Object.freeze({kind:'sum' as const,column:column(sum[1]),top:+sum[2],bottom:+sum[3]});
  const ref=/^([A-Za-z_][A-Za-z_0-9]{0,30})!([A-Z]{1,3})([1-9]\d{0,6})$/u.exec(text);
  if(ref?.[1] && ref[2] && ref[3] && +ref[3]<=1048576 && column(ref[2])<=16384)
    return Object.freeze({kind:'ref' as const,sheet:ref[1],column:column(ref[2]),top:+ref[3],bottom:+ref[3]});
  return undefined;
}
export function translateRow(text:string, row:number) {
  return text.replace(/([A-Z]+)\d+/gu,(_,letters: string)=>letters+row);
}

export function indexedGrid(bytes?:Uint8Array,signal?:AbortSignal):PlainGridSource | undefined {
  if (!bytes || bytes.length<128*1024) return;
  const known=indexed.get(bytes);
  if (known!==undefined) return known ?? undefined;
  if (!Buffer.from(bytes.buffer,bytes.byteOffset,Math.min(512,bytes.length)).includes('<worksheet xmlns="')) return;
  // In the supported grammar all markup and formula tokens are ASCII.
  // Index UTF-8 byte offsets without constructing a workbook-sized UTF-16
  // string. Only a row requested by a reader decodes its inline text.
  const payload=Buffer.from(bytes.buffer,bytes.byteOffset,bytes.byteLength);
  if (!isUtf8(payload)) throw new TypeError('Invalid UTF-8 worksheet data');
  const result=scanGrid(payload,signal);
  indexed.set(bytes,result ?? null);
  return result;
}

// Keep one bounded lexical window rather than retaining a Latin-1 copy
// of every worksheet through a regex capture. Each internal boundary is
// immediately after an ASCII </row>, so offsets stay UTF-8 byte offsets
// and neither a multibyte value nor an XML escape is split across scans.
const windowBytes=48*1024;
function unsafeXml(text:string) {
  return /\xef\xbf[\xbe\xbf]|[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/u.test(text) || text.includes(']]>');
}
function scanGrid(payload:Buffer,signal?:AbortSignal):PlainGridSource|undefined {
  const firstBlock=payload.toString('latin1',0,windowBytes);
  const header=start.exec(firstBlock)?.[0];
  if(!header || unsafeXml(header))return;
  const end=payload.lastIndexOf('</sheetData>');
  if(end<header.length)return;
  const suffix=payload.toString('latin1',end);
  const tail=finish.exec(suffix);
  if(!tail || tail.index || unsafeXml(suffix))return;
  const positions:number[]=[], numbers:number[]=[], offsets:number[]=[], hidden=new Set<number>();
  if (tail[1] && (!tail[2] || tail[4]===undefined)) return;
  const filter=tail[1] && tail[2] && tail[4]!==undefined ? Object.freeze({reference:tail[2],columnId:Number(tail[3]),
    values:Object.freeze([...tail[4].matchAll(/val="([^"]+)"/gu)].flatMap(m=>m[1]??[]))}) : undefined;
  const limits=filter?.reference.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/u);
  const filterColumn=filter && limits?.[1] && column(limits[1])+filter.columnId;
  const selected=new Set(filter?.values);
  if (filter && (!limits?.[3] || !filterColumn || filterColumn>column(limits[3]) ||
    Number(limits[2])<1 || Number(limits[4])>1048576 || Number(limits[2])>=Number(limits[4]))) return;
  let terminalRow:number|undefined;
  let first=16385, last=0, count=0, formulas=0;
  let base=header.length, pos=0, text='';
  while (base+pos<end) {
    if (pos===text.length) {
      signal?.throwIfAborted();
      base+=pos;
      pos=0;
      const stop=base+windowBytes>=end ? -1 : payload.indexOf('</row>',base+windowBytes);
      text=payload.toString('latin1',base,stop<0||stop>=end?end:stop+6);
      if(unsafeXml(text))return;
    }
    if ((numbers.length & 1023)===0) signal?.throwIfAborted();
    rowOpen.lastIndex=pos;
    const open=rowOpen.exec(text);
    if (!open) {
      if (base+text.length===end && /^\s*$/u.test(text.slice(pos))) break;
      return;
    }
    const row=Number(open[1]);
    if (open[2]) hidden.add(row);
    if (row<= (numbers.at(-1)??0) || row>1048576) return;
    positions.push(base+pos);
    numbers.push(row);
    offsets.push(count);
    pos=rowOpen.lastIndex;
    let prev=0,rowFormulas=0;
    const inFilter=limits && row>Number(limits[2]) && row<=Number(limits[4]);
    let included=!inFilter;
    while (true) {
      cell.lastIndex=pos;
      const m=cell.exec(text);
      if (!m) break;
      if (!m[1]) return;
      const c=column(m[1]);
      if (Number(m[2])!==row || c<=prev || c>16384) return;
      if (m[3]==='inlineStr') {
        if (m[4] || m[6]===undefined || (m[6].length>32767 && Buffer.from(m[6],'latin1').toString('utf8').length>32767) || /_x[\dA-F]{4}_/iu.test(m[6])) return;
      } else if (m[3]==='b') {
        if (m[4] || m[5]===undefined || !['0','1'].includes(m[5])) return;
      } else {
        if (m[5]===undefined || !Number.isFinite(parseXlsxNumberLiteral(m[5]))) return;
        if (m[4]) {
          if (!rowExpression(m[4],row)) {
            if (terminalRow || !terminalExpression(m[4],row)) return;
            terminalRow=row;
          }
          rowFormulas++;
          formulas++;
        }
      }
      if(inFilter && c===filterColumn) {
        if (!m[5] || m[3] && m[3]!=='n') return;
        included=selected.has(String(parseXlsxNumberLiteral(m[5])));
      }
      count++;
      first=Math.min(first,c);last=Math.max(last,c);
      prev=c;pos=cell.lastIndex;
    }
    if (included===!!open[2] || terminalRow===row && rowFormulas>1) return;
    rowClose.lastIndex=pos;
    if (!rowClose.exec(text)) return;
    pos=rowClose.lastIndex;
  }
  if (!count || base+pos>end) return;
  offsets.push(count);
  positions.push(base+pos);
  if (hidden.size && !filter) return;
  const body=Buffer.from(header+suffix,'latin1').toString('utf8');
  return new PlainGridSource(payload,body,Uint32Array.from(numbers),
    Uint32Array.from(positions), Uint32Array.from(offsets),first,last,formulas,hidden,filter,terminalRow);
}

export class PlainGridSource {
  readonly #bytes:Buffer;
  readonly #numbers:Uint32Array;
  readonly #positions:Uint32Array;
  readonly #offsets:Uint32Array;
  readonly #header:string;
  readonly #hidden:ReadonlySet<number>;
  constructor(bytes:Buffer,header:string,numbers:Uint32Array,positions:Uint32Array,offsets:Uint32Array,
      readonly first:number, readonly last:number,readonly formulas:number, hidden:ReadonlySet<number>,
      readonly filter?:Readonly<{reference:string;columnId:number;values:readonly string[]}>,readonly terminalRow?:number) {
    this.#hidden=hidden;
    this.#bytes=bytes;
    this.#numbers=numbers;
    this.#positions=positions;
    this.#offsets=offsets;
    this.#header=header;
    Object.freeze(this);
  }
  hidden(row:number){return this.#hidden.has(row);}
  header() { return parseOoxmlXml(this.#header,'worksheet'); }
  get rowCount(){ return this.#numbers.length; }
  get count(){return itemAt(this.#offsets, this.rowCount);}
  number(index:number){return itemAt(this.#numbers, index);}
  offset(index:number){return itemAt(this.#offsets, index);}
  runLength(from:number,to:number){
    if(!Number.isInteger(from)||!Number.isInteger(to)||from<0||from>to||to>this.rowCount)throw new RangeError('Invalid row span');
    return itemAt(this.#positions, to)-itemAt(this.#positions, from);
  }
  copyRun(from:number,to:number,target:Buffer,offset:number){
    const size=this.runLength(from,to);
    if(offset<0||offset+size>target.byteLength)throw new RangeError('Invalid output buffer');
    return this.#bytes.copy(target,offset,this.#positions[from],this.#positions[to]);
  }
  raw(from:number,to:number){return this.#bytes.toString('utf8',this.#positions[from],this.#positions[to]);}
  get prefix(){return this.#bytes.toString('utf8',0,this.#positions[0]);}
  get suffix(){return this.#bytes.toString('utf8',this.#positions[this.rowCount]);}
  cells(index:number,id:string, row=this.number(index)){
    const text=this.raw(index,index+1);
    rowOpen.lastIndex=0;
    rowOpen.exec(text);
    type GridContent = {kind:'inlineString';value:{kind:'plain';text:string}} | {kind:'boolean';value:boolean}
      | {kind:'number';value:number;lexical?:string};
    const values: Array<{row:number;column:number;reference:string;id:string;storageType:string;phonetic:false;content:GridContent;formula?:{kind:'normal';text:string}}>=[];
    let pos=rowOpen.lastIndex;
    while (true) {
      cell.lastIndex=pos;
      const m=cell.exec(text);
      if (!m) break;
      pos=cell.lastIndex;
      if (!m[1] || (m[3]==='inlineStr' ? m[6]===undefined : m[5]===undefined)) throw new Error('Invalid XLSX paged cell payload');
      const reference=m[1]+String(row);
      const content: GridContent=m[3]==='inlineStr' ? {kind:'inlineString',value:Object.freeze({kind:'plain',text:decodeSpreadsheetText(decode(m[6]??''))})}
        :m[3]==='b' ? {kind:'boolean', value:m[5]==='1'}
        :{kind:'number',value:parseXlsxNumberLiteral(m[5]??''),...optionalField('lexical', m[5])};
      values.push(Object.freeze({row,column:column(m[1]),reference,id:id+':cell:'+reference,
        storageType:m[3]??'n',phonetic:false,content:Object.freeze(content),
        ...(m[4] && {formula:Object.freeze({kind:'normal',text:row===this.number(index)?m[4]:translateRow(m[4],row)})})}));
    }
    return Object.freeze(values);
  }
}

// During one source draft or compile, a formula-free page index is proof
// that the part has no cross-sheet formula hosts. An ordinary XML worksheet
// never qualifies merely because the current visible cells look empty.
const passiveParts=new WeakMap<object,ReadonlySet<string>>();
export function registerPassiveGridParts(entries:object,sheets:Iterable<{partPath:string;pages?:{formulas:number}}, void, void>) {
  const paths=new Set<string>();
  for(const sheet of sheets)if(sheet.pages?.formulas===0)paths.add(sheet.partPath);
  if(paths.size)passiveParts.set(entries,paths);
  else passiveParts.delete(entries);
}
export function isPassiveGridPart(entries:object,path:string) {
  return passiveParts.get(entries)?.has(path)===true;
}
