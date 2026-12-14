import { record } from '@mokrew/contracts/schema';
import type { CanvasEnvironment } from '@mokrew/contracts/environment';

type Canvas = Awaited<ReturnType<CanvasEnvironment['context']>>;
export type ScanInk = 'none' | 'blue' | 'red' | 'green' | 'dark';
export type ScanRect = [number, number, number, number];
export type ScanScope = { bounds: ScanRect; contains(x: number, y: number): boolean };
export interface ScanFilter { turn: number; deskew: number; sharpen: number; ink: ScanInk; quality?: number }
export function scanFilter(value: unknown): ScanFilter {
  const data = record(value);
  function number(key: string, min: number, max: number) {
    const entry = data[key] ?? 0;
    if (typeof entry !== 'number' || !Number.isFinite(entry) || entry < min || entry > max) throw new RangeError('Invalid scan parameter ' + key);
    return entry;
  }
  const turn = number('turn', 0, 270);
  if (turn % 90) throw new RangeError('Scan rotation must be a quarter turn');
  const ink = data.ink ?? 'none';
  if (ink !== 'none' && ink !== 'blue' && ink !== 'red' && ink !== 'green' && ink !== 'dark') throw new TypeError('Invalid scan ink color');
  const quality = data.quality === undefined ? undefined : number('quality', 25, 95);
  return { turn, deskew: number('deskew', -15, 15), sharpen: number('sharpen', 0, 100), ink, quality };
}
export const editsScanPixels = (filter: ScanFilter) => filter.deskew !== 0 || filter.sharpen > 0 || filter.ink !== 'none' || filter.quality !== undefined;
const luma = (r: number, g: number, b: number) => .2126*r + .7152*g + .0722*b;

function imageBackground(data: Uint8ClampedArray, width: number, height: number): [number, number, number] {
  const corner: number[][] = [];
  const step = Math.max(1,Math.floor(Math.min(width,height)/160));
  const inset = Math.max(2,Math.floor(Math.min(width,height)/48));
  for (let y = 0; y < height; y += step) {
    for (const x of [inset, Math.max(0,width-inset-1)]) {
      const at = (y*width+x)*4;
      if (data[at+3]! < 250) continue;
      corner.push([data[at]!,data[at+1]!,data[at+2]!]);
    }
  }
  corner.sort((a,b)=>luma(a[0]!,a[1]!,a[2]!)-luma(b[0]!,b[1]!,b[2]!));
  const color = corner[Math.floor(corner.length*.83)];
  return color ? [color[0]!,color[1]!,color[2]!] : [255,255,255];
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
      const r=data[at]!,g=data[at+1]!,b=data[at+2]!;
      const delta = ink==='blue' ? b-Math.max(r,g) : ink==='red' ? r-Math.max(g,b) : g-Math.max(r,b);
      if (data[at+3]!>=96 && (ink==='dark' ? luma(r,g,b)<145 : delta>=18 && Math.min(r,g,b)<220)) mask[p]=1;
    }
  }
  const filtered=new Uint8ClampedArray(data);
  for (let y=top; y<bottom; y++) for (let x=left; x<right; x++) {
    const p=y*width+x;
    if (!mask[p]) continue;
    const pigment=[0,0,0];
    let count=0;
    for (const [dx,dy] of [[-5,0],[5,0],[0,-5],[0,5],[-8,-6],[8,-6],[-8,6],[8,6]] as const) {
      const xx=x+dx, yy=y+dy;
      if (xx<0||xx>=width||yy<0||yy>=height) continue;
      const sample=yy*width+xx, offset=sample*4;
      if (mask[sample] || data[offset+3]!<250 || luma(data[offset]!,data[offset+1]!,data[offset+2]!)<175) continue;
      pigment[0]!+=data[offset]!;
      pigment[1]!+=data[offset+1]!;
      pigment[2]!+=data[offset+2]!;
      count++;
    }
    for (let color=0;color<3;color++) filtered[p*4+color]=count ? pigment[color]!/count : background[color]!;
    removed++;
  }
  data.set(filtered);
  return removed;
}

function sharpen(data: Uint8ClampedArray, width: number, height: number, amount: number, signal: AbortSignal) {
  const copied=new Uint8ClampedArray(data);
  const amountScale=amount*.018;
  const stride=width*4;
  for (let y=1;y<height-1;y++) {
    if (y%64===0) signal.throwIfAborted();
    for (let x=1;x<width-1;x++) {
      const at=y*stride+x*4;
      for (let c=0;c<3;c++) {
        const i=at+c;
        const blur=(copied[i-stride-4]!+2*copied[i-stride]!+copied[i-stride+4]!
          +2*copied[i-4]!+4*copied[i]!+2*copied[i+4]!
          +copied[i+stride-4]!+2*copied[i+stride]!+copied[i+stride+4]!)/16;
        const detail=copied[i]!-blur;
        if (Math.abs(detail)>2) data[i]=copied[i]!+detail*amountScale;
      }
    }
  }
}

export async function adjustScan(drawing: Canvas, input: Uint8Array, filter: ScanFilter,
  region: ScanScope | undefined, signal: AbortSignal, retainedMask=false) {
  const image=await drawing.loadImage(Buffer.from(input));
  if (image.width<4||image.height<4||image.width*image.height>30_000_000) throw new RangeError('Scan adjustments require a raster image between 4 × 4 and 30 million pixels');
  signal.throwIfAborted();
  const base=drawing.createCanvas(image.width,image.height);
  const context=base.getContext('2d');
  context.drawImage(image,0,0);
  let pixels=context.getImageData(0,0,base.width,base.height);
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
  let result=base;
  if (filter.deskew!==0) {
    result=drawing.createCanvas(base.width,base.height);
    const rotated=result.getContext('2d');
    const radians=filter.deskew*Math.PI/180;
    const cos=Math.abs(Math.cos(radians)), sin=Math.abs(Math.sin(radians));
    const scale=Math.min(base.width/(base.width*cos+base.height*sin),base.height/(base.width*sin+base.height*cos));
    rotated.fillStyle='rgb('+background.join(',')+')';
    rotated.fillRect(0,0,result.width,result.height);
    rotated.translate(result.width/2,result.height/2);
    rotated.rotate(radians);
    rotated.scale(scale,scale);
    rotated.drawImage(base,-base.width/2,-base.height/2);
  }
  const output=result.getContext('2d');
  if (filter.sharpen>0) {
    pixels=output.getImageData(0,0,result.width,result.height);
    sharpen(pixels.data,result.width,result.height,filter.sharpen,signal);
    output.putImageData(pixels,0,0);
  }
  signal.throwIfAborted();
  const mimeType=filter.quality===undefined?'image/png':'image/jpeg';
  const bytes=filter.quality===undefined?result.toBuffer('image/png'):result.toBuffer('image/jpeg',filter.quality);
  return { mimeType, bytes, removed };
}
