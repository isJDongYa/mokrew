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
// Domain data only. No document paths, relationship IDs, unrelated styles,
// hidden text or raw XML should cross the local clipboard boundary.
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { findParagraphLocation } from './documentTree.js';
import type { WordSessionSnapshot } from '../wordTypes.js';
import type { WordParagraph, WordRun } from './wordModel.js';
import type { RunProperties } from './wordFormatting.js';
type Point = {paragraphId:string; offset:number};
type Range = {start:Point;end:Point};
type Style = NonNullable<WordSessionSnapshot['word']['styleSheet']>['styles'][number];
type Run = {
  text:string; format:RunProperties; href?:string; symbol?: Omit<NonNullable<WordRun['symbol']>,'character'>;
  named?:{name:string;format:Style['runFormat'];direct:RunProperties};
};
type Paragraph = Pick<WordParagraph, 'numberingId'|'numberingDefinition'|'numberingLevel'> & {
  runs:Run[];paragraphStyle?:Pick<Style,'name'|'runFormat'|'paragraphFormat'>;listValue?:number;
};
type Image = {index:number;offset:number;base64:string;mimeType:string;width?:number;height?:number;alt?:string};
type Table = {after:number;rows:string[][]};
function isPoint(point: unknown):point is Point {
  return !!point && typeof point==='object' && 'paragraphId' in point && typeof point.paragraphId==='string'
    && 'offset' in point && typeof point.offset==='number';
}
function isRange(range:unknown):range is Range {
  return !!range && typeof range==='object' && 'start' in range && 'end' in range && isPoint(range.start) && isPoint(range.end);
}
const limit=10_000_000;
export function docxClipboardFragment(ast:WordSessionSnapshot,range:unknown,resource:(name:string)=>Uint8Array) {
  if (!isRange(range)) return;
  const {start,end}=range;
  const {blocks,bookmarks,settings}=ast.word;
  if(settings?.documentProtection?.enforcement||ast.word.trackChanges)return;
  const a=findParagraphLocation(blocks,start?.paragraphId),b=findParagraphLocation(blocks,end?.paragraphId);
  if(!a||!b||a.container!==b.container||a.index>b.index||b.index-a.index>128)return;
  // Ordinary single paragraphs can use HTML. A symbol needs its source
  // code point and font even if the drawn glyph differs from the stored text.
  // A cell has its own paragraph
  // list, so it must never be expanded into adjacent cells or its owner table.
  if(a.index===b.index&&!a.cellId&&!a.paragraph.runs.some(r=>r.symbol))return;
  const selection=a.container.slice(a.index,b.index+1);
  const indices=new Map<string,number>();
  const paragraphs:Paragraph[]=[],tables:Table[]=[],images:Image[]=[];
  const styles=new Map<string,Style>((ast.word.styleSheet?.styles??[]).map(s=>[s.id,s]));
  let size=0;
  for(const block of selection){
    if(block.type==='image'&&block.inParagraph)continue;
    if(block.type==='table'){
      const rows:string[][]=[];
      for(const row of block.rows){
        const cells:string[]=[];
        for(const cell of row.cells){
          const [p]=cell.blocks;
          if((cell.colSpan??1)>1||cell.verticalMerge||cell.blocks.length!==1||p?.type!=='paragraph'||/[\n\t\r]/u.test(p.text)
            ||p.runs.some(r=>r.hidden||r.image||r.revision||r.fieldId||r.math))return;
          cells.push(p.text);
        }
        if(cells.length<2||rows.length&&itemAt(rows, 0).length!==cells.length)return;
        rows.push(cells);
      }
      if(!rows.length||tables.at(-1)?.after===paragraphs.length-1)return;
      tables.push({after:paragraphs.length-1,rows});
      continue;
    }
    if(block.type!=='paragraph'||block.parentContentControlId)return;
    const from=block.id===start.paragraphId?start.offset:0;
    const to=block.id===end.paragraphId?end.offset:block.text.length;
    if(!Number.isInteger(from)||!Number.isInteger(to)||from<0||to<from||to>block.text.length)return;
    let cursor=0;
    const runs:Run[]=[];
    for(const r of block.runs){
      if(r.hidden||r.revision||r.fieldId||r.math||r.noteReference||r.ruby)return;
      const at=cursor;
      cursor+=r.text.length;
      if(r.image&&at>=from&&(at<to||to===block.text.length&&block.id!==end.paragraphId)){
        const image=r.image,path=image.resourceId;
        const mimeType=ast.container.parts.find(part=>part.path===path)?.contentType;
        if(!path||!mimeType||!['image/png','image/jpeg','image/gif'].includes(mimeType)||image.placement==='anchor')return;
        const data=resource(path);
        size+=data.length;
        if(size>limit)return;
        images.push({index:paragraphs.length,offset:at-from,base64:Buffer.from(data).toString('base64'),
          mimeType,...optionalField('width', image.width),...optionalField('height', image.height),...optionalField('alt', image.alt)});
      }
      if(at>=to||cursor<=from)continue;
      const text=r.text.slice(Math.max(0,from-at),to-at);
      if(!text)continue;
      const keys=['bold','italic','fontFamily','asciiFont','eastAsiaFont','complexScriptFont',
        'fontSize','complexScriptFontSize','color','underlineStyle','strike','verticalAlign','characterSpacing'] as const;
      const format:RunProperties=Object.fromEntries(keys.filter(k=>r[k]!==undefined).map(k=>[k,r[k]]));
      const style=r.styleId === undefined ? undefined : styles.get(r.styleId);
      const named=style?.type==='character'
        ? {name:style.name,format:style.runFormat,
          direct:Object.fromEntries(keys.filter(key=>format[key]!==undefined && r.directFormat?.[key]!==undefined)
            .map(key=>[key,r.directFormat?.[key]]))}
        : undefined;
      if(r.symbol && text!==r.symbol.character)return;
      const symbol=r.symbol && {...optionalField('codePoint', r.symbol.codePoint),...optionalField('fontFamily', r.symbol.fontFamily),
        ...(r.symbol.extended?{extended:true}:{})};
      runs.push({text,format,...optionalField('href', r.href),...(named?{named}:{}),...(symbol?{symbol}:{})});
    }
    indices.set(block.id,paragraphs.length);
    const style=block.styleId === undefined ? undefined : styles.get(block.styleId);
    const paragraphStyle=style?.type==='paragraph'
      ? { name:style.name,runFormat:style.runFormat,paragraphFormat:style.paragraphFormat } : undefined;
    paragraphs.push({runs,...optionalField('paragraphStyle', paragraphStyle),...optionalField('numberingId', block.numberingId),...optionalField('numberingLevel', block.numberingLevel),
      ...optionalField('listValue', block.listMarker?.kind==='text' ? block.listMarker.fieldCounters[block.numberingLevel??0] : undefined),...optionalField('numberingDefinition', block.numberingDefinition)});
  }
  const marks: { name: string; begin: number; finish: number; start: number; end: number }[]=[];
  for(const b of bookmarks){
    const begin=indices.get(b.startParagraphId),finish=indices.get(b.endParagraphId??b.startParagraphId);
    if(begin===undefined||finish===undefined||begin===0&&b.startOffset<start.offset||
       finish===paragraphs.length-1&&b.endOffset!==undefined&&b.endOffset>end.offset)continue;
    marks.push({name:b.name,begin,finish,start:b.startOffset-(begin===0?start.offset:0),end:(b.endOffset??Number.NaN)-(finish===0?start.offset:0)});
  }
  // A text-only selection still needs its per-script fonts and run boundaries.
  // HTML contains the projected glyph fonts, which can differ from the source AST.
  if(!paragraphs.length)return;
  const completeList=start.offset===0 && end.offset===b.paragraph.text.length && !tables.length
    && paragraphs.length>1 && paragraphs.every(p=>p.numberingId && p.numberingDefinition);
  const result={paragraphs,tables,images,marks,...(completeList?{completeList:true}:{})};
  if(JSON.stringify(result).length>16_000_000)return;
  return structuredClone(result);
}
