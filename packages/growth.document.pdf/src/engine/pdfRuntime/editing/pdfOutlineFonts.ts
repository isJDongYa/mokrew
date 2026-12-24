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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import { encodePdfTextStringHex } from '@mokrew/document/pdf/syntax/pdfTextString';
import { pdfDict, pdfName, pdfRef, pdfStream } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import { pdfAuthoredContentDraft } from './pdfAuthoredContentDraft.js';

type Segment=['m'|'l'|'c'|'h',...number[]];
export type Glyph={width:number;path:Segment[]};
const num=(value:number)=>String(Math.round(value*1000)/1000);
const ascii=(value:string)=>Buffer.from(value,'ascii');
const operands={m:2,l:2,c:6,h:0} as const;

type TextSource={runs:{text:string}[];glyphs:Record<string,Glyph>};
function prepareGlyphs(source:TextSource) {
  const output=new Map<string,Glyph&{bounds:number[]}>();
  let segments=0;
  for(const run of source.runs) for(const char of run.text) {
    if(output.has(char)) continue;
    const glyph=source.glyphs && Object.hasOwn(source.glyphs,char) ? source.glyphs[char] : undefined;
    if(output.size>=4096 || !glyph || !Number.isFinite(glyph.width) || glyph.width<0 || glyph.width>4000
      || !isList(glyph.path)||glyph.path.length>2048||(segments+=glyph.path.length)>120_000
      || glyph.path.some(segment=>!isList(segment)||!Object.hasOwn(operands,segment[0])
        ||segment.length!==operands[segment[0]]+1||segment.slice(1).some(value=>typeof value!=='number'||!Number.isFinite(value)||Math.abs(value)>5000))
      || !glyph.path.length && !/^\s$/u.test(char)) throw new RangeError('无效的 PDF 文字字形');
    const points=glyph.path.flatMap(([, ...coordinates])=>coordinates);
    const xs=points.filter((_,i)=>i%2===0),ys=points.filter((_,i)=>i%2===1);
    const bounds=points.length?[Math.min(...xs),Math.min(...ys),Math.max(...xs),Math.max(...ys)]:[0,0,0,0];
    output.set(char,{...glyph,bounds});
  }
  return output;
}

function cmap(chars:string[]) {
  const rows=chars.map((char,i)=>'<'+(i+1).toString(16).padStart(2,'0')+'> <'+encodePdfTextStringHex(char).slice(4)+'>');
  const maps: string[]=[];
  for(let from=0;from<rows.length;from+=64) {
    const group=rows.slice(from,from+64);
    maps.push(group.length+' beginbfchar\n'+group.join('\n')+'\nendbfchar');
  }
  return ascii(['/CIDInit /ProcSet findresource begin','12 dict begin','begincmap',
    '/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def','/CMapName /MokrewContents def','/CMapType 2 def',
    '1 begincodespacerange','<00> <FF>','endcodespacerange',...maps,
    'endcmap','CMapName currentdict /CMap defineresource pop','end','end',''].join('\n'));
}

export function buildPdfOutlineFonts(source:TextSource,add:(value:import('@mokrew/document/pdf/syntax/pdfValues').PdfValue)=>ReturnType<typeof pdfRef>,prefix:string) {
  const prepared=prepareGlyphs(source);
  const codes=new Map<string,{font:string;hex:string}>();
  const fonts:Record<string,ReturnType<typeof pdfRef>>={};
  const characters=[...prepared.keys()];
  for(let offset=0;offset<characters.length;offset+=255) {
    const font=prefix+(offset/255+1);
    const chars=characters.slice(offset,offset+255);
    const names=chars.map((char,i)=>{
      const code=i+1;
      codes.set(char,{font,hex:code.toString(16).padStart(2,'0')});
      return 'g'+code;
    });
    const box=[0,0,0,0];
    const widths:number[]=[];
    const refs=chars.map(char=>{
      const glyph=prepared.get(char);
      if(!glyph)throw new RangeError('无效的 PDF 文字字形');
      const {width,path,bounds}=glyph;
      widths.push(width);
      for(const i of [0,1,2,3]) box[i]=i<2?Math.min(itemAt(box,i),itemAt(bounds,i)):Math.max(itemAt(box,i),itemAt(bounds,i));
      const outline=path.map(([name,...args])=>[...args.map(num),name].join(' '));
      const header=[width,0,...bounds].map(num).join(' ')+' d1';
      return add(pdfAuthoredContentDraft([header,...outline,...(path.length?['f']:[])].join('\n')));
    });
    fonts[font]=add(pdfDict({Type:pdfName('Font'),Subtype:pdfName('Type3'),Name:pdfName(font),FontBBox:box,
      FontMatrix:[.001,0,0,.001,0,0],CharProcs:pdfDict(Object.fromEntries(names.map((value,i)=>[value,itemAt(refs, i)]))),
      Encoding:pdfDict({Type:pdfName('Encoding'),Differences:[1,...names.map(pdfName)]}),
      FirstChar:1,LastChar:chars.length,Widths:widths,Resources:pdfDict({}),ToUnicode:add(pdfStream(cmap(chars)))}));
  }
  return {codes,fonts};
}
