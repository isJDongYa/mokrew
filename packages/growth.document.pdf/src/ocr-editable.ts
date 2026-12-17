import { resolvePdfSystemFont } from './engine/pdfRuntime/font/pdfSystemFonts.js';

type OutlineOperation = 'm' | 'l' | 'c' | 'h';
type OutlineSegment = [OutlineOperation, ...number[]];
type FontPath =
  | { type: 'moveTo' | 'lineTo'; x: number; y: number }
  | { type: 'curveTo'; x1: number; y1: number; x2: number; y2: number; x3: number; y3: number }
  | { type: 'closePath' };
type Glyph = { width: number; path: OutlineSegment[] };
type Color = [number, number, number];
type Raster = { width: number; height: number; data: Uint8ClampedArray };

export function editableOcrGlyphs(lines: string[], environment: Parameters<typeof resolvePdfSystemFont>[1]) {
  const glyphs: Record<string, Glyph> = {};
  const characters = new Set(lines.flatMap(line => Array.from(line)));
  if (characters.size > 4096) throw new RangeError('Too many different characters in the editable OCR text');
  for (const char of characters) {
    if (/^\s$/u.test(char)) { glyphs[char] = { width: 278, path: [] }; continue }
    const codePoint = char.codePointAt(0);
    let selected: Glyph | undefined;
    for (const family of ['Helvetica', 'SimSun']) {
      resolvePdfSystemFont(family, environment, ({ trueTypeFont }) => {
        const id = trueTypeFont?.glyphIndexForCodePoint(codePoint);
        if (!id) return false;
        const outline: FontPath[] | undefined = trueTypeFont.glyphPath(id);
        const width = trueTypeFont.advanceWidth(id);
        if (!outline?.length || width === null) return false;
        const scale = 1000 / trueTypeFont.unitsPerEm;
        const point = (number: number) => Math.round(number * scale * 1000) / 1000;
        const path = outline.map((step): OutlineSegment => {
          if (step.type === 'moveTo' || step.type === 'lineTo') return [step.type === 'moveTo' ? 'm' : 'l', point(step.x), point(step.y)];
          if (step.type === 'curveTo') return ['c', point(step.x1), point(step.y1), point(step.x2), point(step.y2), point(step.x3), point(step.y3)];
          return ['h'];
        });
        selected = { width: point(width), path };
        return true;
      });
      if (selected) break;
    }
    if (!selected) throw new Error('No local outline font can render OCR character ' + char + ' (U+' + codePoint?.toString(16).toUpperCase() + ')');
    glyphs[char] = selected;
  }
  return glyphs;
}

export function editableOcrColors(image: Raster, rect: number[], width: number, height: number,
  region:number[]=[0,0,width,height], adjacent:{rect:number[]}[]=[]): { background: Color; color: Color; cover:number[] } {
  const left = Math.max(0, Math.floor(rect[0]! / width * image.width));
  const right = Math.min(image.width - 1, Math.ceil(rect[2]! / width * image.width) - 1);
  const top = Math.max(0, Math.floor((1 - rect[3]! / height) * image.height));
  const bottom = Math.min(image.height - 1, Math.ceil((1 - rect[1]! / height) * image.height) - 1);
  if (left >= right || top >= bottom) throw new Error('识别区域太小，无法判断文字背景，已保留原图');
  const edge: Color[] = [], interior: Color[] = [];
  const strideX = Math.max(1, Math.floor((right - left) / 120));
  const strideY = Math.max(1, Math.floor((bottom - top) / 30));
  const sample = (x: number, y: number): Color => {
    const offset = (y * image.width + x) * 4;
    return [image.data[offset]! / 255, image.data[offset + 1]! / 255, image.data[offset + 2]! / 255];
  };
  for (let x = left; x <= right; x += strideX) {
    edge.push(sample(x, top), sample(x, bottom));
    for (let y = top; y <= bottom; y += strideY) interior.push(sample(x, y));
  }
  for (let y = top; y <= bottom; y += strideY) edge.push(sample(left, y), sample(right, y));
  const luminance = ([r, g, b]: Color) => .213 * r + .715 * g + .072 * b;
  const background = edge.sort((a, b) => luminance(a) - luminance(b))[Math.floor(edge.length / 2)] ?? [1, 1, 1];
  const difference = (color: Color) => Math.abs(luminance(color) - luminance(background));
  const ink = interior.sort((a, b) => difference(b) - difference(a))[Math.floor(interior.length * .10)];
  const color: Color = ink && difference(ink) > .12 ? ink : luminance(background) > .5 ? [0, 0, 0] : [1, 1, 1];
  // A flat patch is safe only where the outer ring is uniform and the
  // interior can be explained by ink/background mixtures (including AA).
  const exterior: Color[] = [];
  const rim = Math.max(1, Math.round(image.width / width));
  for (let x=left; x<=right; x+=strideX) {
    if (top>=rim) exterior.push(sample(x,top-rim));
    if (bottom+rim<image.height) exterior.push(sample(x,bottom+rim));
  }
  for (let y=top; y<=bottom; y+=strideY) {
    if (left>=rim) exterior.push(sample(left-rim,y));
    if (right+rim<image.width) exterior.push(sample(right+rim,y));
  }
  const vector=color.map((v,i)=>v-background[i]!);
  const norm=vector.reduce((sum,v)=>sum+v*v,0);
  const mismatch=interior.filter(pixel=>{
    const t=Math.min(1,Math.max(0,pixel.reduce((sum,v,i)=>sum+(v-background[i]!)*vector[i]!,0)/norm));
    return pixel.some((v,i)=>Math.abs(v-background[i]!-vector[i]!*t)>.12);
  }).length;
  const mixed=exterior.filter(pixel=>pixel.some((v,i)=>Math.abs(v-background[i]!)>.10)).length;
  if (!exterior.length || mixed>exterior.length*.12 || mismatch>interior.length*.08) {
    throw new Error('识别文字背景复杂，单色覆盖可能损失原图。已保留原图，可选择只写入可搜索文字层。');
  }
  // The recognizer can return a box through the antialiased edge of ink.
  // Only extend the background across ink connected to that edge. Preserve
  // the actual text metrics, the user's clipping region and adjacent lines.
  const cover=[...rect];
  const extend=(side:number,axis:number,index:number,from:number,to:number,step:number,unit:number)=>{
    const sign=side<2?-1:1;
    const cap=Math.min(2,(rect[3]!-rect[1]!)*.15);
    const limit=step<0?0:(axis===0?image.width:image.height)-1;
    let offset=0;
    for(let i=from;i<=to;i++) {
      for(let d=0;d*unit<=cap;d++){
        const at=index+d*step;
        if((at-limit)*step>0)break;
        const rgb=axis===0?sample(at,i):sample(i,at);
        const opacity=rgb.reduce((sum,v,k)=>sum+(v-background[k]!)*vector[k]!,0)/norm;
        if(opacity<.05 || rgb.some((v,k)=>Math.abs(v-background[k]!-vector[k]!*Math.min(1,opacity))>.12))break;
        offset=Math.max(offset,(d+1)*unit);
      }
    }
    if(!offset)return;
    let space=Math.min(cap,Math.max(0,sign*(region[side]!-rect[side]!)));
    const other=1-axis;
    for(const line of adjacent){
      if(line.rect===rect || line.rect[other+2]!<=rect[other]! || line.rect[other]!>=rect[other+2]!)continue;
      const distance=sign*(line.rect[(side+2)%4]!-rect[side]!);
      if(distance>=0)space=Math.min(space,distance/2);
    }
    cover[side]=rect[side]!+sign*Math.min(space,offset+.75);
  };
  extend(0,0,left,top,bottom,-1,width/image.width);
  extend(2,0,right,top,bottom,1,width/image.width);
  extend(1,1,bottom,left,right,1,height/image.height);
  extend(3,1,top,left,right,-1,height/image.height);
  return { background, color, cover };
}
