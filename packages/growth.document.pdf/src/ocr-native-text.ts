import type { OcrLine } from '@mokrew/document/canvas/image-recognition';

type Box = OcrLine['rect'];
type PdfText = {
  text?: string; source?: string; fontSize?: number; height?: number;
  x?: number; y?: number; width?: number; transform?: number[];
  advances?: [string, number, number][];
  verticalGlyphs?: { start:number; end:number; points:number[] }[];
};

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
  const textItems=Array.isArray(page.textItems) ? page.textItems as PdfText[] : [];
  const native=textItems.filter(item=>item.source!=='ocr' && item.text?.trim());
  const recognized=textItems.filter(item=>item.source==='ocr');
  const boxes=recognized.flatMap(item=>{
    const rect=textBounds(item,0,item.text?.length??0);
    return rect ? [rect] : [];
  });
  const overlap=(rect:Box)=>boxes.some(other=>Math.min(other[2],rect[2])>Math.max(other[0],rect[0])
    && Math.min(other[3],rect[3])>Math.max(other[1],rect[1]));
  const images=Array.isArray(page.images) ? page.images.length : 0;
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
        const first=words[start]!, last=words[index-1]!;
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
