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
import { text, finite, shape, optional, list } from '@mokrew/contracts/response-checks';
import { numbers, itemAt, isList } from '@mokrew/contracts/field-values';
import type { OcrLine } from '@mokrew/document/canvas/image-recognition';

type Box = OcrLine['rect'];
type PdfText = {
  text?: string; source?: string; fontSize?: number; height?: number;
  x?: number; y?: number; width?: number; transform?: number[];
  advances?: [string, number, number][];
  verticalGlyphs?: { start:number; end:number; points:number[] }[];
};

function validAdvance(value: unknown): value is [string, number, number] {
  return isList(value) && value.length===3 && text(value[0]) && finite(value[1]) && finite(value[2]);
}

const isPdfText = shape<PdfText>({
  text: optional(text), source: optional(text), fontSize: optional(finite), height: optional(finite),
  x: optional(finite), y: optional(finite), width: optional(finite), transform: optional(numbers),
  advances: optional(list(validAdvance)),
  verticalGlyphs: optional(list(shape({ start: finite, end: finite, points: numbers }))),
});

const segmenter=new Intl.Segmenter(undefined,{granularity:'word'});
const normalize=(text:string)=>text.normalize('NFKC').toLowerCase().replace(/[^\p{L}\p{N}\p{M}]/gu,'');
const join=(boxes:Box[]):Box=>boxes.reduce(([l,b,r,t],box)=>
  [Math.min(l,box[0]),Math.min(b,box[1]),Math.max(r,box[2]),Math.max(t,box[3])],
  [Infinity,Infinity,-Infinity,-Infinity]);

function bounds(points:number[]):Box {
  const x=points.filter((_,index)=>index%2===0), y=points.filter((_,index)=>index%2===1);
  return [Math.min(...x),Math.min(...y),Math.max(...x),Math.max(...y)];
}

function textBounds(item:PdfText, start:number, end:number):Box|undefined {
  if (item.verticalGlyphs?.length) {
    const quads=item.verticalGlyphs.filter(glyph=>glyph.start<end && glyph.end>start).map(glyph=>bounds(glyph.points));
    return quads.length ? join(quads) : undefined;
  }
  const {text,width,height,x,y}=item;
  if (!text || !width || !height || x===undefined || y===undefined) return;
  const [a=1,b=0,c=0,d=1]=item.transform ?? [];
  const along=Math.hypot(a,b), across=Math.hypot(c,d);
  if (!along || !across) return;
  let left=start/text.length,right=end/text.length;
  if (item.advances?.map(([glyph])=>glyph).join('')===text) {
    let offset=0,advance=0,from=0,to=0;
    for (const [glyph,step] of item.advances) {
      if (offset+glyph.length<=start) from=advance+step;
      if (offset<end) to=advance+step;
      offset+=glyph.length;
      advance+=step;
    }
    if (advance>0 && to>from) { left=from/advance; right=to/advance }
  }
  return bounds([left,right].flatMap(fraction=>[-.26,.88].flatMap(rise=>[
    x+fraction*width*a/along+rise*height*c/across,y+fraction*width*b/along+rise*height*d/across,
  ])));
}

export function pdfOcrCoverage(page:Record<string,unknown>) {
  const textItems=isList(page.textItems) ? page.textItems.filter(isPdfText) : [];
  const native=textItems.filter(item=>item.source!=='ocr' && item.text?.trim());
  const recognized=textItems.filter(item=>item.source==='ocr');
  const boxes=recognized.flatMap(item=>{
    const rect=textBounds(item,0,item.text?.length??0);
    return rect ? [rect] : [];
  });
  const overlap=(rect:Box)=>boxes.some(other=>Math.min(other[2],rect[2])>Math.max(other[0],rect[0])
    && Math.min(other[3],rect[3])>Math.max(other[1],rect[1]));
  const images=isList(page.images) ? page.images.length : 0;
  return {native,existing:recognized.length,images,overlap};
}

export function removeRecognizedNativeText(lines:OcrLine[], native:PdfText[]) {
  const positions=new Map<string,Box[]>();
  for (const item of native) {
    const text=item.text;
    if (!text) continue;
    const parts=[{segment:text,index:0},...[...segmenter.segment(text)].filter(word=>word.isWordLike)];
    for (const {segment,index} of parts) {
      const key=normalize(segment), box=key && textBounds(item,index,index+segment.length);
      if (!box || !box.every(Number.isFinite)) continue;
      const ranges=positions.get(key);
      if (ranges) ranges.push(box);
      else positions.set(key,[box]);
    }
  }
  const covered=(text:string,box:Box)=>{
    const area=(box[2]-box[0])*(box[3]-box[1]);
    return positions.get(normalize(text))?.some(native=>{
      const width=Math.min(box[2],native[2]+1)-Math.max(box[0],native[0]-1);
      const height=Math.min(box[3],native[3]+1)-Math.max(box[1],native[1]-1);
      return width>0 && height>0 && width*height>=area*.6;
    });
  };
  let skippedNative=0;
  const runs=lines.flatMap(line=>{
    const {text,rect,confidence,words}=line;
    if (covered(text,rect)) { skippedNative++; return [] }
    if (!words?.length) return [line];
    const duplicate=words.map(word=>Boolean(covered(text.slice(word.start,word.end),word.rect)));
    if (!duplicate.includes(true)) return [line];
    const distinct:OcrLine[]=[];
    let start=0;
    for (let index=0;index<=words.length;index++) {
      if (index<words.length && !duplicate[index]) continue;
      if (index>start) {
        const first=itemAt(words, start), last=itemAt(words, index-1);
        const content=text.slice(start===0 ? 0 : first.start,index===words.length ? text.length : last.end).trim();
        if (content) {
          const original=text.indexOf(content,start===0 ? 0:first.start);
          const parts=words.slice(start,index);
          distinct.push({text:content,confidence,rect:join(parts.map(word=>word.rect)),
            words:parts.map(word=>({...word,start:word.start-original,end:word.end-original}))});
        }
      }
      if (index<words.length) skippedNative++;
      start=index+1;
    }
    return distinct;
  });
  return {runs,skippedNative};
}

type ExtractedSpan = { text:string; rect:Box; source:'native'|'image' };
const graphemes = new Intl.Segmenter(undefined,{granularity:'grapheme'});

function insideRegion(box:Box,region:Box) {
  const x=(box[0]+box[2])/2,y=(box[1]+box[3])/2;
  return x>=region[0] && x<=region[2] && y>=region[1] && y<=region[3];
}

// This projection is private to the region picker. Native characters must never
// become OCR candidates or be written back as a second text layer.
function nativeSpans(item:PdfText,region:Box):ExtractedSpan[] {
  const text=item.text;
  if(!text)return [];
  const full=textBounds(item,0,text.length);
  if(!full || full[2]<=region[0] || full[0]>=region[2] || full[3]<=region[1] || full[1]>=region[3])return [];
  if(full[0]>=region[0]&&full[2]<=region[2]&&full[1]>=region[1]&&full[3]<=region[3]) {
    return [{text,rect:full,source:'native'}];
  }
  const spans:ExtractedSpan[]=[];
  const append=(value:string,box:Box|undefined)=>{
    if(!box || !value || !insideRegion(box,region))return;
    const last=spans.at(-1);
    if(last){last.text+=value;last.rect=join([last.rect,box])}
    else spans.push({text:value,rect:box,source:'native'});
  };
  if(item.verticalGlyphs?.length) {
    for(const glyph of item.verticalGlyphs)append(text.slice(glyph.start,glyph.end),bounds(glyph.points));
  } else {
    const measured=item.advances?.map(row=>row[0]).join('')===text?item.advances:undefined;
    const total=measured?.reduce((sum,[,step])=>sum+step,0)??0;
    if(measured && total>0) {
      // Scale the advance axis without re-scanning the whole run once per glyph.
      const { advances: _advances, ...metric } = item;
      let pen=0;
      for(const [glyph,step] of measured) {
        append(glyph,textBounds(metric,pen/total*text.length,(pen+step)/total*text.length));
        pen+=step;
      }
    } else {
      const { advances: _advances, ...metric } = item;
      for(const {segment,index} of graphemes.segment(text)) append(segment,textBounds(metric,index,index+segment.length));
    }
  }
  return spans.filter(span=>span.text.trim());
}

export function pdfRegionText(native:PdfText[], runs:OcrLine[], region:Box) {
  const selected=native.flatMap(item=>nativeSpans(item,region));
  const spans=[...selected];
  const nativeCount=spans.length;
  const recognized:{text:string;confidence:number}[]=[];
  for(const run of runs) {
    if(!run.text.trim()||!insideRegion(run.rect,region)) continue;
    const covered=selected.some(({rect})=>{
      const width=Math.min(run.rect[2],rect[2])-Math.max(run.rect[0],rect[0]);
      const height=Math.min(run.rect[3],rect[3])-Math.max(run.rect[1],rect[1]);
      return width>0 && height>0 && width*height>=.8*(run.rect[2]-run.rect[0])*(run.rect[3]-run.rect[1]);
    });
    if(!covered){
      spans.push({text:run.text,rect:run.rect,source:'image'});
      recognized.push({text:run.text,confidence:run.confidence});
    }
  }
  const imageCount=spans.length-nativeCount;
  const sorted=spans.sort((a,b)=>b.rect[3]-a.rect[3]||a.rect[0]-b.rect[0]);
  const lines:ExtractedSpan[][]=[];
  for(const span of sorted) {
    const row=lines.at(-1);
    const a=row?.[0]?.rect,b=span.rect;
    if(row && a && Math.min(a[3],b[3])-Math.max(a[1],b[1])>.45*Math.min(a[3]-a[1],b[3]-b[1]))row.push(span);
    else lines.push([span]);
  }
  const text=lines.map(row=>row.sort((a,b)=>a.rect[0]-b.rect[0]).reduce((value,span,index)=>{
    const prev=row[index-1];
    const gap=prev && span.rect[0]-prev.rect[2]>.14*(span.rect[3]-span.rect[1]);
    return value+(gap&&!/\s$/u.test(value)&&!/^\s/u.test(span.text)?' ':'')+span.text;
  },'').trim()).filter(Boolean).join('\n');
  return {text,nativeCount,imageCount,recognized};
}
