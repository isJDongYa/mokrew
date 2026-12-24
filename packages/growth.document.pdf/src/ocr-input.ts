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
import type { CanvasEnvironment } from '@mokrew/contracts/environment';
import type { OcrLine } from '@mokrew/document/canvas/image-recognition';
import { record } from '@mokrew/contracts/schema';
import { readPdfPageGeometry, pdfPageSurfaceTransforms } from './engine/pdfRuntime/geometry/pdfPageGeometry.js';
import { invertPdfMatrix, multiplyPdfMatrix } from './engine/pdfRuntime/geometry/pdfGeometry.js';
import { transformPdfOcrBox } from './engine/pdfRuntime/editing/pdfOcrTextLayer.js';

type Drawing=Awaited<ReturnType<CanvasEnvironment['context']>>;
type Surface=InstanceType<Drawing['Canvas']>;
type Box=OcrLine['rect'];

function options(value:unknown) {
  const data=value===undefined?{}:record(value);
  const {turn=0,deskew=0,threshold=0,denoise=false,contrast=1}=data;
  if(typeof turn!=='number' || ![0,90,180,270].includes(turn)
      || typeof deskew!=='number' || !Number.isFinite(deskew) || Math.abs(deskew)>15
      || typeof threshold!=='number' || !Number.isInteger(threshold) || threshold<0 || threshold>254
      || typeof denoise!=='boolean' || typeof contrast!=='number' || !(contrast>=.5 && contrast<=4)
      || Object.keys(data).some(key=>!['turn','deskew','threshold','denoise','contrast'].includes(key)))
    throw new RangeError('识别输入仅支持直角旋转、±15° 纠偏、降噪、0.5–4 倍对比度和 0–254 二值化阈值。');
  return {turn,deskew,threshold,denoise,contrast};
}
function enhance(canvas:Surface,config:ReturnType<typeof options>,signal:AbortSignal){
  const {denoise,threshold,contrast}=config;
  if(!denoise && !threshold && contrast===1)return;
  const {width,height}=canvas;
  const context=canvas.getContext('2d');
  const pixels=context.getImageData(0,0,width,height),data=pixels.data;
  const gray=new Uint8ClampedArray(width*height);
  for(let i=0,p=0;i<gray.length;i++,p+=4)gray[i]=.299*itemAt(data, p)+.587*itemAt(data, p+1)+.114*itemAt(data, p+2);
  for(let y=0;y<height;y++){
    if(y%64===0)signal.throwIfAborted();
    for(let x=0;x<width;x++){
      const i=y*width+x;
      let v=itemAt(gray, i);
      if(denoise && y>0 && y<height-1 && x>0 && x<width-1) {
        // Remove isolated impulses without blurring edges or whole strokes.
        const a=itemAt(gray, i-1),b=itemAt(gray, i+1),c=itemAt(gray, i-width),d=itemAt(gray, i+width);
        const high=Math.max(a,b,c,d),low=Math.min(a,b,c,d);
        if(high-low<40 && (v<low-50 || v>high+50))v=(a+b+c+d)/4;
      }
      v=(v-128)*contrast+128;
      data[4*i]=data[4*i+1]=data[4*i+2]=threshold?(v>=threshold?255:0):v;
    }
  }
  context.putImageData(pixels,0,0);
}

// Keep the recognition surface detached. Vision reports y-up normalized
// rectangles. The raster and the stored inverse map use y-down pixel edges.
export function prepareOcrInput(crop:Surface,createCanvas:Drawing['createCanvas'],page:Record<string,unknown>,
  region:Box,value:unknown,signal:AbortSignal){
  const config=options(value);
  const mapping=pdfPageSurfaceTransforms(readPdfPageGeometry(page),crop.width,crop.height,region);
  let canvas=crop;
  const degrees=config.turn+config.deskew;
  if(degrees) {
    const angle=degrees*Math.PI/180;
    const c=Math.cos(angle),s=Math.sin(angle);
    const width=Math.ceil(Math.abs(c)*crop.width+Math.abs(s)*crop.height-1e-8);
    const height=Math.ceil(Math.abs(c)*crop.height+Math.abs(s)*crop.width-1e-8);
    canvas=createCanvas(width,height);
    const x=(width-c*crop.width+s*crop.height)/2,y=(height-s*crop.width-c*crop.height)/2;
    const context=canvas.getContext('2d');
    context.fillStyle='#fff';
    context.fillRect(0,0,width,height);
    context.setTransform(c,s,-s,c,x,y);
    context.drawImage(crop,0,0);
    context.resetTransform();
    const forward=[c,s,-s,c,x,y];
    mapping.pageToSurface=multiplyPdfMatrix(forward,mapping.pageToSurface);
    mapping.userToSurface=multiplyPdfMatrix(forward,mapping.userToSurface);
    const surfaceToPage=invertPdfMatrix(mapping.pageToSurface);
    const surfaceToUser=invertPdfMatrix(mapping.userToSurface);
    if(!surfaceToPage||!surfaceToUser) throw new RangeError('PDF 页面坐标不可逆');
    mapping.surfaceToPage=surfaceToPage;
    mapping.surfaceToUser=surfaceToUser;
  }
  enhance(canvas,config,signal);
  const fromVision=multiplyPdfMatrix(mapping.surfaceToPage,[1,0,0,-1,0,canvas.height]);
  function restore(rect:Box):Box|undefined {
    const [l,b,r,t]=transformPdfOcrBox(rect,fromVision);
    const clipped:Box=[Math.max(l,region[0]),Math.max(b,region[1]),Math.min(r,region[2]),Math.min(t,region[3])];
    if (clipped[0]<clipped[2] && clipped[1]<clipped[3])return clipped;
    return undefined;
  }
  const project=(lines:OcrLine[])=>!degrees?lines:lines.flatMap(line=>{
    const rect=restore(line.rect);
    if(!rect)return [];
    return [{...line,rect,...(line.words?{words:line.words.flatMap(word=>{
      const bounds=restore(word.rect);
      return bounds?[{...word,rect:bounds}]:[];
    })}:{})}];
  });
  const bounds:Box=degrees?[0,0,canvas.width,canvas.height]:region;
  return {input:canvas.toBuffer('image/png'),width:canvas.width,height:canvas.height,
    preprocess:{...config,sourceChanged:false},pixelTransform:mapping,bounds,project};
}
