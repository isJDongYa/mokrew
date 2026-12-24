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
import { optionalField, omitUndefined, itemAt } from '@mokrew/contracts/field-values';
import { sheetAddress, sheetColumn, sheetLimits } from '@mokrew/document/sheet-layout';
import { tokenizeXlsxFormula } from '@mokrew/document/xlsx/formula-language';

type Address = { row: number; column: number };
type R1Reference = { start: number; addressStart: number; end: number; reference: string; scope?: {sheet?:string;sheetEnd?:string;workbook?:string} };
const row = 'R(\\[-?\\d+\\]|\\d*)';
const col = 'C(\\[-?\\d+\\]|\\d*)';
const cellOperand = new RegExp('^'+row+col,'iu');
const rowRange = new RegExp('^'+row+':'+row,'iu');
const columnRange = new RegExp('^'+col+':'+col,'iu');
const singleAxis = new RegExp('^('+row+'|'+col+')','iu');
const qualifier = /^(?:'((?:[^']|'')+)'|((?:\[[^\]\r\n]+\])?[\p{L}\p{N}_.]+(?::[\p{L}\p{N}_.]+)?))!/u;

export function r1c1Address(address: Address): string { return 'R'+address.row+'C'+address.column }

function relative(axis: string, value: number, origin: number, absolute: boolean): string {
  if (absolute) return axis+value;
  const offset = value-origin;
  return offset ? axis+'['+offset+']' : axis;
}

export function showR1C1Formula(source: string, origin: Address): string {
  if (!source.startsWith('=')) return source;
  let tokens: readonly { type: string; value: string; start: number; end: number; axis?: string; first?:string; last?:string }[];
  try { tokens = tokenizeXlsxFormula(source) } catch { return source }
  let output = source;
  for (const token of tokens.toReversed()) {
    let value: string;
    if (token.type === 'reference') {
      const cell = sheetAddress(token.value.replaceAll('$',''));
      if (!cell) continue;
      value = relative('R',cell.row,origin.row,/\$\d/u.test(token.value))
        +relative('C',cell.column,origin.column,token.value.startsWith('$'));
    } else if (token.type === 'axisRange' && token.first && token.last) {
      const axis = token.axis === 'row' ? 'R' : 'C';
      value = [token.first,token.last].map(item=>{
        const bare = item.replaceAll('$','');
        const coordinate = axis === 'R' ? Number(bare) : sheetAddress(bare+'1')?.column;
        if (!coordinate) throw new Error('Invalid worksheet coordinate');
        return relative(axis,coordinate,axis==='R'?origin.row:origin.column,item.startsWith('$'));
      }).join(':');
    } else continue;
    output = output.slice(0,token.start)+value+output.slice(token.end);
  }
  return output;
}

function axis(value: string, origin: number, limit: number) {
  const absolute = /^\d+$/u.test(value);
  const number = absolute ? Number(value) : origin+Number(value.slice(1,-1));
  return number>0 && number<=limit ? {value:number,absolute} : undefined;
}

function sourceCell(row: string, column: string, origin: Address): string {
  const r = axis(row,origin.row,sheetLimits.rows), c = axis(column,origin.column,sheetLimits.columns);
  return r && c ? (c.absolute?'$':'')+sheetColumn(c.value)+(r.absolute?'$':'')+r.value : '#REF!';
}

function sourceAxis(value: string, kind: 'row'|'column', origin: Address): string {
  const position = axis(value,origin[kind],kind==='row'?sheetLimits.rows:sheetLimits.columns);
  return position ? (position.absolute?'$':'')+(kind==='row'?position.value:sheetColumn(position.value)) : '#REF!';
}

function matchR1C1(rest: string, origin: Address) {
  const cell = cellOperand.exec(rest);
  if (cell && endBoundary(rest,cell[0].length)) {
    return { length:cell[0].length, reference:sourceCell(itemAt(cell,1),itemAt(cell,2),origin) };
  }
  for (const [kind,pattern] of [['row',rowRange],['column',columnRange]] as const) {
    const range = pattern.exec(rest);
    if (!range || !endBoundary(rest,range[0].length)) continue;
    const first = sourceAxis(itemAt(range,1),kind,origin), last = sourceAxis(itemAt(range,2),kind,origin);
    return {length:range[0].length,reference:first==='#REF!'||last==='#REF!'?'#REF!':first+':'+last};
  }
  const single = singleAxis.exec(rest);
  if (!single || !endBoundary(rest,single[0].length)) return;
  const operand = single[2] ?? single[3] ?? '';
  const coordinate = sourceAxis(operand,single[2]!==undefined?'row':'column',origin);
  return {length:single[0].length,reference:coordinate==='#REF!'?coordinate:coordinate+':'+coordinate};
}

function endBoundary(text: string, index: number): boolean {
  return !/[\p{L}\p{N}_.[(]/u.test(text[index] ?? '');
}

export function r1c1FormulaReferences(source: string, origin: Address): R1Reference[] {
  const references: R1Reference[] = [];
  let index = 0;
  while (index<source.length) {
    const rest = source.slice(index);
    const quoted = /^"(?:""|[^"])*(?:"|$)/u.exec(rest);
    if (quoted) { index += quoted[0].length; continue }
    const sheet = qualifier.exec(rest);
    const prefix = sheet?.[0] ?? '';
    const position = index+prefix.length;
    const match = index>0 && /[\p{L}\p{N}_.]/u.test(source.charAt(index-1)) ? undefined : matchR1C1(source.slice(position),origin);
    if (match) {
      const name = (sheet?.[1]?.replaceAll("''","'") ?? sheet?.[2]) ?? '';
      const external = /\[([^\]]+)\](.*)/u.exec(name);
      const [sheetName,sheetEnd] = (external?.[2] ?? name).split(':');
      const scope = sheet ? omitUndefined({sheet:sheetName,sheetEnd,workbook:external?.[1]}) : undefined;
      references.push({start:index,addressStart:position,end:position+match.length,reference:match.reference,...optionalField('scope', scope)});
      index = position+match.length;
      continue;
    }
    if (prefix) { index += prefix.length; continue }
    if (source[index] === '[') {
      let depth = 1;
      while (++index<source.length && depth) {
        if (source[index] === '[') depth++;
        if (source[index] === ']') depth--;
      }
      continue;
    }
    index++;
  }
  return references;
}

export function readR1C1Formula(source: string, origin: Address): string {
  if (!source.startsWith('=')) return source;
  let output = source;
  for (const {addressStart,end,reference} of r1c1FormulaReferences(source,origin).toReversed()) {
    output = output.slice(0,addressStart)+reference+output.slice(end);
  }
  return output;
}

export function readR1C1Address(source: string, origin: Address): string {
  const sheet = qualifier.exec(source)?.[0] ?? '';
  const value = source.slice(sheet.length);
  const refs = value.split(':').map(part=>{
    const match = cellOperand.exec(part);
    return match && match[0].length===part.length ? sourceCell(itemAt(match,1),itemAt(match,2),origin).replaceAll('$','') : undefined;
  });
  return refs.length<=2 && refs.every(ref=>ref && ref!=='#REF!') ? sheet+refs.join(':') : source;
}
