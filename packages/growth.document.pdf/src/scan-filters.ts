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
import { record } from '@mokrew/contracts/schema';
import type { CanvasEnvironment } from '@mokrew/contracts/environment';

type Canvas = Awaited<ReturnType<CanvasEnvironment['context']>>;
export type ScanInk = 'none' | 'blue' | 'red' | 'green' | 'dark';
export type ScanRect = [number, number, number, number];
export type ScanScope = { bounds: ScanRect; contains(x: number, y: number): boolean };
export interface ScanFilter { turn: number; deskew: number; ink: ScanInk; clearPaper: boolean; quality?: number }
export function scanFilter(value: unknown): ScanFilter {
  const data = record(value);
  for (const key of Object.keys(data)) {
    if (!['turn','deskew','ink','clearPaper','quality'].includes(key)) throw new TypeError('Unknown scan parameter ' + key);
  }
  function number(key: string, min: number, max: number) {
    const entry = data[key] ?? 0;
    if (typeof entry !== 'number' || !Number.isFinite(entry) || entry < min || entry > max) throw new RangeError('Invalid scan parameter ' + key);
    return entry;
  }
  const turn = number('turn', 0, 270);
  if (turn % 90) throw new RangeError('Scan rotation must be a quarter turn');
  const ink = data.ink ?? 'none';
  if (ink !== 'none' && ink !== 'blue' && ink !== 'red' && ink !== 'green' && ink !== 'dark') throw new TypeError('Invalid scan ink color');
  if (data.clearPaper !== undefined && typeof data.clearPaper !== 'boolean') throw new TypeError('Invalid paper correction');
  const quality = data.quality === undefined ? undefined : number('quality', 25, 95);
  return { turn, deskew: number('deskew', -15, 15), ink, clearPaper: data.clearPaper===true, ...(quality !== undefined && { quality }) };
}
export const editsScanPixels = (filter: ScanFilter) => filter.clearPaper || filter.deskew !== 0 || filter.ink !== 'none' || filter.quality !== undefined;
const luma = (r: number, g: number, b: number) => .2126*r + .7152*g + .0722*b;

function imageBackground(data: Uint8ClampedArray, width: number, height: number): [number, number, number] {
  const corner: number[][] = [];
  const step = Math.max(1,Math.floor(Math.min(width,height)/160));
  const inset = Math.max(2,Math.floor(Math.min(width,height)/48));
  for (let y = 0; y < height; y += step) {
    for (const x of [inset, Math.max(0,width-inset-1)]) {
      const at = (y*width+x)*4;
      if (itemAt(data, at+3) < 250) continue;
      corner.push([itemAt(data, at),itemAt(data, at+1),itemAt(data, at+2)]);
    }
  }
  corner.sort((a,b)=>luma(itemAt(a, 0),itemAt(a, 1),itemAt(a, 2))-luma(itemAt(b, 0),itemAt(b, 1),itemAt(b, 2)));
  const color = corner[Math.floor(corner.length*.83)];
  return color ? [itemAt(color, 0),itemAt(color, 1),itemAt(color, 2)] : [255,255,255];
}

// Estimate the local paper tone from the upper quartile of low-chroma
// samples. A pictorial area, a mask edge or a dark rule is not paper.
function clearPaper(data:Uint8ClampedArray,width:number,height:number,signal:AbortSignal) {
  const step=Math.max(24,Math.ceil(Math.min(width,height)/24));
  const cols=Math.ceil(width/step),rows=Math.ceil(height/step);
  const paper=new Float32Array(rows*cols);
  for (let row=0;row<rows;row++) {
    signal.throwIfAborted();
    for(let col=0;col<cols;col++) {
      const histogram=new Uint32Array(256);
      let count=0,total=0;
      for(let y=row*step;y<Math.min((row+1)*step,height);y+=2) {
        for(let x=col*step;x<Math.min((col+1)*step,width);x+=2) {
          const i=(y*width+x)*4;
          const r=itemAt(data, i),g=itemAt(data, i+1),b=itemAt(data, i+2);
          total++;
          if(data[i+3]!==255 || Math.max(r,g,b)-Math.min(r,g,b)>22)continue;
          const tone=Math.round(luma(r,g,b));
          if(tone<145)continue;
          histogram[tone]=itemAt(histogram, tone)+1;
          count++;
        }
      }
      if(count<total*.45)continue;
      let above=0;
      for(let tone=255;tone>=145;tone--) {
        above+=itemAt(histogram, tone);
        if(above>=count*.25) {paper[row*cols+col]=tone;break}
      }
    }
  }
  for(let y=0;y<height;y++) {
    if(y%32===0)signal.throwIfAborted();
    const v=Math.max(0,(y+.5)/step-.5),top=Math.floor(v),bottom=Math.min(rows-1,top+1),fy=v-top;
    for(let x=0;x<width;x++) {
      const i=(y*width+x)*4;
      const r=itemAt(data, i),g=itemAt(data, i+1),b=itemAt(data, i+2);
      const chroma=Math.max(r,g,b)-Math.min(r,g,b);
      if(data[i+3]!==255||chroma>22)continue;
      const u=Math.max(0,(x+.5)/step-.5),left=Math.floor(u),right=Math.min(cols-1,left+1),fx=u-left;
      const local=(1-fy)*((1-fx)*itemAt(paper, top*cols+left)+fx*itemAt(paper, top*cols+right))
        +fy*((1-fx)*itemAt(paper, bottom*cols+left)+fx*itemAt(paper, bottom*cols+right));
      if(local<145)continue;
      // Fade only close to the estimated tone. Preserve ink and colored stamps.
      const blend=Math.min(1,(luma(r,g,b)-local+25)/22,(23-chroma)/9);
      if(blend<=0)continue;
      data[i]=r+(255-r)*blend;
      data[i+1]=g+(255-g)*blend;
      data[i+2]=b+(255-b)*blend;
    }
  }
}

function eraseInk(data: Uint8ClampedArray, width: number, height: number, ink: Exclude<ScanInk, 'none'>,
  background: [number,number,number], region: ScanScope | undefined, signal: AbortSignal) {
  const box = region?.bounds ?? [0,0,1,1];
  const left=Math.max(0,Math.floor(box[0]*width)), right=Math.min(width,Math.ceil(box[2]*width));
  const top=Math.max(0,Math.floor(box[1]*height)), bottom=Math.min(height,Math.ceil(box[3]*height));
  const mask = new Uint8Array(width*height);
  let removed = 0;
  for (let y=top; y<bottom; y++) {
    if (y%64===0) signal.throwIfAborted();
    for (let x=left; x<right; x++) {
      if (region && !region.contains((x + .5) / width, (y + .5) / height)) continue;
      const p=y*width+x, at=p*4;
      const r=itemAt(data, at),g=itemAt(data, at+1),b=itemAt(data, at+2);
      const delta = ink==='blue' ? b-Math.max(r,g) : ink==='red' ? r-Math.max(g,b) : g-Math.max(r,b);
      if (itemAt(data, at+3)>=96 && (ink==='dark' ? luma(r,g,b)<145 : delta>=18 && Math.min(r,g,b)<220)) mask[p]=1;
    }
  }
  const filtered=new Uint8ClampedArray(data);
  for (let y=top; y<bottom; y++) for (let x=left; x<right; x++) {
    const p=y*width+x;
    if (!mask[p]) continue;
    const pigment:[number, number, number]=[0,0,0];
    let count=0;
    for (const [dx,dy] of [[-5,0],[5,0],[0,-5],[0,5],[-8,-6],[8,-6],[-8,6],[8,6]] as const) {
      const xx=x+dx, yy=y+dy;
      if (xx<0||xx>=width||yy<0||yy>=height) continue;
      const sample=yy*width+xx, offset=sample*4;
      if (mask[sample] || itemAt(data, offset+3)<250 || luma(itemAt(data, offset),itemAt(data, offset+1),itemAt(data, offset+2))<175) continue;
      pigment[0]+=itemAt(data, offset);
      pigment[1]+=itemAt(data, offset+1);
      pigment[2]+=itemAt(data, offset+2);
      count++;
    }
    for (let color=0;color<3;color++) filtered[p*4+color]=count ? itemAt(pigment, color)/count : itemAt(background, color);
    removed++;
  }
  data.set(filtered);
  return removed;
}

export async function adjustScan(drawing: Canvas, input: Uint8Array, filter: ScanFilter,
  region: ScanScope | undefined, signal: AbortSignal, retainedMask=false) {
  const image=await drawing.loadImage(Buffer.from(input));
  if (image.width<4||image.height<4||image.width*image.height>30_000_000) throw new RangeError('Scan adjustments require a raster image between 4 × 4 and 30 million pixels');
  signal.throwIfAborted();
  const base=drawing.createCanvas(image.width,image.height);
  const context=base.getContext('2d');
  context.drawImage(image,0,0);
  const pixels=context.getImageData(0,0,base.width,base.height);
  const background=imageBackground(pixels.data,base.width,base.height);
  // The decoded image includes its PDF mask. The replacement command
  // preserves that mask on the original grid, so never apply it twice.
  if(retainedMask){
    for(let i=3;i<pixels.data.length;i+=4)pixels.data[i]=255;
    context.putImageData(pixels,0,0);
  }
  if (filter.quality !== undefined && pixels.data.some((value, index) => index % 4 === 3 && value !== 255)) {
    throw new Error('JPEG compression requires an opaque scan image');
  }
  let removed=0;
  if (filter.ink!=='none') {
    if (filter.ink==='dark'&&!region) throw new Error('Select the handwritten area before removing dark ink');
    removed=eraseInk(pixels.data,base.width,base.height,filter.ink,background,region,signal);
    context.putImageData(pixels,0,0);
  }
  if(filter.clearPaper){
    clearPaper(pixels.data,base.width,base.height,signal);
    context.putImageData(pixels,0,0);
  }
  let result=base;
  if (filter.deskew!==0) {
    result=drawing.createCanvas(base.width,base.height);
    const rotated=result.getContext('2d');
    const radians=filter.deskew*Math.PI/180;
    const cos=Math.abs(Math.cos(radians)), sin=Math.abs(Math.sin(radians));
    const scale=Math.min(base.width/(base.width*cos+base.height*sin),base.height/(base.width*sin+base.height*cos));
    rotated.fillStyle=filter.clearPaper?'white':'rgb('+background.join(',')+')';
    rotated.fillRect(0,0,result.width,result.height);
    rotated.translate(result.width/2,result.height/2);
    rotated.rotate(radians);
    rotated.scale(scale,scale);
    rotated.drawImage(base,-base.width/2,-base.height/2);
  }
  signal.throwIfAborted();
  const mimeType=filter.quality===undefined?'image/png':'image/jpeg';
  const bytes=filter.quality===undefined?result.toBuffer('image/png'):result.toBuffer('image/jpeg',filter.quality);
  return { mimeType, bytes, removed };
}
