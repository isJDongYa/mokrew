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
import { wordEquationField } from './wordEquationField.js';
import { wordResultSwitch } from '@mokrew/docx-shared/table-formula';
import { parseWordFieldInstruction } from '@mokrew/docx-shared/field-syntax';

type Field = {
  id: string; instruction: string; paragraphId:string; sourcePartPath:string;
  ordinal:number; sourceOrder?:number; sourceStartOrder?:number;
  hiddenByParent?:boolean; locked?:boolean; result?:string; preserveReason?:string; nestedFieldIds?:string[];
};
type Block = {
  id?: string; styleId?:string;
  rows?: {cells?:{blocks?: Block[]}[]}[];
};
type Word = {fields:Field[]; blocks:Block[]; styles?: {id:string; name?:string}[]};
type Instruction=NonNullable<ReturnType<typeof parseWordFieldInstruction>>;
type Display = {
  text:string; level?:number; direction?:'ltr'; fontFamily?:string; fontSize?:number;
  codePoint?:number; fixedLine?:boolean;
};
const equation=/^EQ\s/iu;
const intrinsic=/^(?:AUTONUM(?:LGL|OUT)?|BIDIOUTLINE|SYMBOL)(?:\s|$)/iu;
const heading=/^(?:heading|标题)\s*([1-9])$/iu;

// These complex fields have no result run in the file. Their value depends
// on the current story, not on the last explicit update of a stored cache.
export function usesIntrinsicResult(instruction:string) {
  if (equation.test(instruction.trim())) return !!wordEquationField(instruction);
  if (!intrinsic.test(instruction.trim())) return false;
  const code=parseWordFieldInstruction(instruction,['f','s']);
  if (!code || [...code.switches.values()].some(values=>values.length!==1)) return false;
  return !!(code.command==='SYMBOL'?wordSymbolField(code):numbering(code,0,{headings:[],body:0}));
}

export function wordSymbolField({args,switches}:Instruction):Display|undefined {
  const literal=args[0];
  if (args.length!==1 || !literal || !/^(?:\d+|0x[\da-f]+)$/iu.test(literal)
    || [...switches.keys()].some(key=>!['a','u','j','f','s','h'].includes(key))
    || ['a','u','j'].filter(key=>switches.has(key)).length>1) return;
  const value=Number(literal);
  if (!Number.isInteger(value) || value<32 || value>0x10ffff || (value>=0xd800 && value<=0xdfff)) return;
  if (switches.has('a') && value>=127) return;
  let text=String.fromCodePoint(value);
  if (switches.has('j')) {
    if (value>0xffff) return;
    const bytes=Uint8Array.from(value<=255?[value]:[value>>8,value&255]);
    try { text=new TextDecoder('shift_jis',{fatal:true}).decode(bytes) } catch { return }
    if (Array.from(text).length!==1) return;
  }
  if (/\p{Cc}/u.test(text) || text==='\ufffe' || text==='\uffff') return;
  const size=switches.get('s')?.[0], family=switches.get('f')?.[0];
  if (size!==undefined && (typeof size!=='string' || !/^\d+$/u.test(size) || Number(size)<1 || Number(size)>1638)) return;
  if (family!==undefined && (typeof family!=='string' || !family.trim() || family.length>255 || /\p{Cc}/u.test(family))) return;
  return {text, ...optionalField('codePoint', text.codePointAt(0)), ...(family?{fontFamily:family.trim()}:{}),
    ...(size?{fontSize:Number(size)}:{}), ...(switches.has('h')?{fixedLine:true}:{})};
}

type Sequence={headings:number[]; body:number};
const outlineFormats=['ROMAN','ALPHABETIC','Arabic','alphabetic','roman','Arabic','alphabetic','roman','Arabic'];

function numbering({command,args,switches}:Instruction,level:number,series:Sequence):Display|undefined {
  const allowed=command==='AUTONUM'?['s','*']:command==='AUTONUMLGL'?['s','e','*']:[];
  if (args.length || [...switches.keys()].some(key=>!allowed.includes(key))) return;
  const separator=switches.get('s')?.[0] ?? (command==='BIDIOUTLINE'?'-':'.');
  if (typeof separator!=='string' || [...separator].length!==1 || /\p{Cc}/u.test(separator)) return;
  const outline=command==='AUTONUMOUT';
  const prefix=command==='AUTONUMLGL'||command==='BIDIOUTLINE';
  const format=switches.get('*')?.[0] ?? (outline && level?outlineFormats[level-1]:'Arabic');
  if (!format || typeof format!=='string') return;
  const {headings}=series;
  if (level) {
    headings.length=level;
    headings[level-1]=(headings[level-1]??0)+1;
    series.body=0;
  } else series.body++;
  const number=level?itemAt(headings, level-1):series.body;
  const current=wordResultSwitch(String(number),format);
  if (!current) return;
  const values=prefix?headings.slice(0,level?level-1:headings.length).filter(Boolean).map(String):[];
  values.push(current);
  const suffix=outline&&level>=6?')':switches.has('e')?'':separator;
  return {text:values.join(separator)+suffix,level,...(command==='BIDIOUTLINE'?{direction:'ltr'}:{})};
}

export function bindWordIntrinsicFields<T extends Word>(word:T,documentPart:string) {
  const targets=new Map<string,Field[]>();
  for (const field of word.fields) {
    if (field.sourcePartPath!==documentPart || field.hiddenByParent || field.preserveReason
      || field.nestedFieldIds?.length || (!intrinsic.test(field.instruction.trim()) && !equation.test(field.instruction.trim()))) continue;
    let list=targets.get(field.paragraphId);
    if (!list) targets.set(field.paragraphId,list=[]);
    list.push(field);
  }
  if (!targets.size) return word;
  const styles=new Map(word.styles?.map(style=>[style.id,style.name]));
  const displays=new Map<string,Display>();
  const sequences=new Map<string,Sequence>();
  function visit(blocks:Block[]) {
    for (const block of blocks) {
      for (const row of block.rows??[]) for (const cell of row.cells??[]) visit(cell.blocks??[]);
      const fields=block.id&&targets.get(block.id);
      if (!fields) continue;
      const id=block.styleId??'';
      const level=Number((heading.exec(id)??heading.exec(styles.get(id)??''))?.[1]??0);
      fields.sort((a,b)=>(a.sourceStartOrder??a.ordinal)-(b.sourceStartOrder??b.ordinal));
      for (const field of fields) {
        if (equation.test(field.instruction.trim())) {
          const display=!field.locked && wordEquationField(field.instruction);
          if (display) displays.set(field.id,display);
          continue;
        }
        const code=parseWordFieldInstruction(field.instruction,['f','s']);
        if (!code || [...code.switches.values()].some(values=>values.length!==1)) continue;
        let seq=sequences.get(code.command);
        if (!seq) sequences.set(code.command,seq={headings:[],body:0});
        const display=code.command==='SYMBOL'?wordSymbolField(code):numbering(code,level,seq);
        if ((!field.locked || !field.result) && display) displays.set(field.id,display);
      }
    }
  }
  visit(word.blocks);
  return {...word,fields:word.fields.map(field=>displays.has(field.id)?{...field,intrinsic:displays.get(field.id)}:field)};
}
