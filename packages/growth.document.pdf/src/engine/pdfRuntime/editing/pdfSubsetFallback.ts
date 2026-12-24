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
import { itemAt, isObject } from '@mokrew/contracts/field-values';
import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';
import { pdfFontDescriptorForFont, pdfFontFileStreamForDescriptor } from '../font/pdfFontDescriptors.js';
import { decodeAndMeasurePdfText } from '../font/pdfTextRun.js';
import type { parsePdfDocumentModel } from '../document/pdfDocumentModel.js';
import type { createPdfFontDefinition } from '../font/pdfFontDefinition.js';
import { planPdfEditableFont } from './pdfEditableFont.js';
import { makePdfTextEncoder } from './pdfPageTextEditing.js';

type Pdf = ReturnType<typeof parsePdfDocumentModel>;
type NativeGlyph={text:string;codeBytes:number[];advance:number};
type Run={
  font:ReturnType<typeof createPdfFontDefinition>;
  textState:{fontSize:number;charSpacing:number;wordSpacing:number;horizontalScale:number};
  decoded:{glyphs:NativeGlyph[]};
};
type Piece={start:number;end:number;fallback:boolean;codes:string;offset:number;width:number};

const script=(char:string)=>['Han','Latin','Hiragana','Katakana','Hangul','Greek','Cyrillic'].find(
  name=>new RegExp('^\\p{Script='+name+'}$','u').test(char));

// Retain document codes, including non-canonical aliases. Only newly required
// scalars lacking a verified native glyph may use a user-supplied local face.
export function planPdfSubsetFallback(model:Pdf,dictionary:Parameters<typeof pdfFontDescriptorForFont>[1],run:Run,start:number,end:number,
  text:string,base64:string,next:Parameters<typeof planPdfEditableFont>[2]) {
  const {font,textState,decoded}=run;
  const {fontSize,charSpacing,horizontalScale}=textState;
  if (!text.length || text.length>4000 || !(fontSize>0 && horizontalScale>0) ||
    /[\p{Control}\p{Mark}\p{Format}\uD800-\uDFFF]/u.test(text)) throw new Error('不能拆分组合字符或复杂文字。请保留原字形。');
  const file=pdfFontFileStreamForDescriptor(model.objects,pdfFontDescriptorForFont(model.objects,dictionary),dictionary);
  if (!font.trueTypeFont || font.fontSource!=='embedded' || file?.sourceKind!=='FontFile2')
    throw new Error('无法核对原字体的字重、字宽和基线。请另选可独立替换的文字，已保留草稿。');
  const native=decodePdfEmbeddedStreamData(model.objects,file.stream);
  const original:NativeGlyph[]=[];
  let cursor=0;
  for (const glyph of decoded.glyphs) {
    if (cursor>=start && cursor<end) original.push(glyph);
    cursor+=glyph.text.length;
  }
  if(original.some(g=>[...g.text].length!==1)) throw new Error('多字符字形必须整体保留。');
  const chars=[...text],encode=makePdfTextEncoder(font);
  const scripts=new Set(original.map(g=>script(g.text)).filter(Boolean));
  // Resolve the unchanged edges first so repeated codepoints need not share bytes.
  let prefix=0,suffix=0;
  while(prefix<original.length && itemAt(original, prefix).text===chars[prefix]) prefix++;
  while(suffix<Math.min(original.length,chars.length)-prefix &&
    original.at(-1-suffix)?.text===chars.at(-1-suffix)) suffix++;
  const known=new Map<string,{codes:string;width:number}|null>();
  const glyphs=chars.map((char,index)=>{
    const unchanged=index<prefix?original[index]:index>=chars.length-suffix?original[original.length+index-chars.length]:undefined;
    if (unchanged) return {codes:Buffer.from(unchanged.codeBytes).toString('latin1'),width:unchanged.advance};
    if (!known.has(char)) {
      try {
        const codes=encode(char);
        const result=decodeAndMeasurePdfText(codes,font,textState);
        if(result.text!==char || result.glyphs.length!==1) throw new Error('原字体的字符映射存在歧义。');
        known.set(char,{codes,width:result.advance});
      } catch(error) {
        if (!isObject(error) || typeof error.code!=='string' || !['PDF_FONT_MISSING_GLYPH','PDF_FONT_UNENCODABLE'].includes(error.code)) throw error;
        const lang=script(char);
        if (!lang || !scripts.has(lang)) throw new Error('缺字与原文的书写系统不匹配，无法核对语言和基线，已保留草稿。');
        known.set(char,null);
      }
    }
    return known.get(char);
  });
  const missing=chars.filter((_,i)=>!glyphs[i]).join('');
  if (!missing) throw new Error('原字体已覆盖这些文字，请直接编辑原生文字。');
  const embedded=planPdfEditableFont(base64,missing,next,model,native);
  let cid=0,offset=0,position=0;
  const pieces:Piece[]=[];
  const cells:{start:number;end:number;offset:number;width:number}[]=[];
  for (const [i,char] of chars.entries()) {
    const g=glyphs[i];
    const width=g?.width ?? (itemAt(embedded.advances, cid)*fontSize/1000+charSpacing)*horizontalScale/100;
    const codes=g?.codes ?? embedded.encoded.slice(cid*2,cid*2+2);
    if (!g) cid++;
    if (!Number.isFinite(width) || width<=0) throw new Error('缺字的字宽不可靠，已保留草稿。');
    const last=pieces.at(-1);
    if (last && last.fallback===!g) {
      last.codes+=codes;
      last.width+=width;
      last.end+=char.length;
    } else pieces.push({start:position,end:position+char.length,fallback:!g,codes,offset,width});
    cells.push({start:position,end:position+char.length,offset,width});
    offset+=width;
    position+=char.length;
  }
  return {embedded,pieces,cells,width:offset};
}
