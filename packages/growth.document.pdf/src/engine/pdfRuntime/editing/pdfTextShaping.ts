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
import bidiFactory, {type Bidi} from 'bidi-js';
import * as hb from 'harfbuzzjs';

// NodeNext exposes the CommonJS export as a namespace in the declaration.
const createBidi = typeof bidiFactory === 'function' ? bidiFactory : bidiFactory.default;
const bidi: Bidi = createBidi();
const graphemes=new Intl.Segmenter('und',{granularity:'grapheme'});
export type PdfShapedGlyph={gid:number;start:number;end:number;x:number;y:number;advance:number;unicode:string};

export function needsPdfShaping(text:string){
  return /[\p{Mark}\p{Script=Arabic}\p{Script=Devanagari}\p{Script=Hebrew}\u200c\u200d]/u.test(text);
}

function scriptOf(grapheme:string) {
  if(/\p{Script=Arabic}/u.test(grapheme))return 'Arab';
  if(/\p{Script=Devanagari}/u.test(grapheme))return 'Deva';
  if(/\p{Script=Hebrew}/u.test(grapheme))return 'Hebr';
  if(/\p{Script=Latin}/u.test(grapheme))return 'Latn';
  return '';
}

// Use UTF-16 offsets throughout. Bidi reorders runs, never the input passed
// to HarfBuzz. One visual cluster can span several logical characters.
function visualRuns(text:string){
  const result=bidi.getEmbeddingLevels(text);
  const order=bidi.getReorderedIndices(text,result);
  const ranks=new Int32Array(text.length);
  order.forEach((source,i)=>ranks[source]=i);
  const runs:{start:number;end:number;level:number;script:string;rank:number}[]=[];
  for(const {index,segment} of graphemes.segment(text)){
    const level=itemAt(result.levels, index),script=scriptOf(segment);
    const last=runs.at(-1),end=index+segment.length;
    if(!last || last.level!==level || (script && last.script && last.script!==script)){
      runs.push({start:index,end,level,script,rank:itemAt(ranks,index)});
    } else {
      last.end=end;
      last.rank=Math.min(last.rank,itemAt(ranks,index));
      last.script ||= script;
    }
  }
  return runs.sort((a,b)=>a.rank-b.rank);
}

export function shapePdfText(data:Buffer,text:string) {
  const font=new hb.Font(new hb.Face(new hb.Blob(Uint8Array.from(data).buffer),0));
  font.setScale(1000,1000);
  const glyphs:PdfShapedGlyph[]=[];
  let x=0;
  const bad=()=>new Error('无法为所选文字建立完整的字形和原文映射，请更换可编辑字体。');
  for(const {start,end,level,script} of visualRuns(text)){
    const buffer=new hb.Buffer();
    buffer.addText(text.slice(start,end));
    buffer.setDirection(level%2===1?hb.Direction.RTL:hb.Direction.LTR);
    if(script)buffer.setScript(script);
    buffer.setLanguage(script==='Arab'?'ar':script==='Deva'?'hi':script==='Hebr'?'he':'und');
    buffer.guessSegmentProperties();
    hb.shape(font,buffer);
    const part=buffer.getGlyphInfosAndPositions();
    if(!part.length||glyphs.length+part.length>8192)throw bad();
    const starts=Array.from(new Set(part.map(g=>start+g.cluster))).sort((a,b)=>a-b);
    if(starts[0]!==start||itemAt(starts,starts.length-1)>=end)throw bad();
    const ends=new Map(starts.map((v,i)=>[v,starts[i+1]??end]));
    let previous=-1;
    for(const g of part){
      const from=start+g.cluster,to=ends.get(from);
      const advance=g.xAdvance??0;
      if(to===undefined || !g.codepoint || g.codepoint>65535 || advance<0 || g.yAdvance || to-from>256)throw bad();
      glyphs.push({gid:g.codepoint,start:from,end:to,x:x+(g.xOffset??0),y:g.yOffset??0,
        advance,unicode:previous===from?'':text.slice(from,to)});
      previous=from;
      x+=advance;
    }
  }
  if(!x)throw bad();
  // Emit the content stream in logical order while leaving each visual
  // position intact. Readers that also consume ToUnicode must not see
  // reversed digits, nor duplicate letters in a multi-glyph cluster.
  glyphs.sort((a,b)=>a.start-b.start);
  for(let left=0;left<glyphs.length;){
    const first=itemAt(glyphs, left);
    let right=left+1;
    while(right<glyphs.length && itemAt(glyphs, right).start===first.start)right++;
    const points=Array.from(text.slice(first.start,first.end));
    if(points.length>=right-left){
      for(let i=left;i<right;i++)itemAt(glyphs, i).unicode=i===right-1 ? points.slice(i-left).join('') : itemAt(points, i-left);
    }
    left=right;
  }
  return {glyphs,advance:x};
}
