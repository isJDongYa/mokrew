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
import { type PdfPreviewPage, type PdfRenderResources } from '@mokrew/document/canvas/images';
import { itemAt, finite, isList, isObject, numbers } from '@mokrew/contracts/field-values';
import { renderPdfPageToCanvas } from '@mokrew/document/canvas/pdfCanvasDevice';

type Field = Record<string, unknown>;
type Box = { left:number; top:number; right:number; bottom:number };
type Outline = { fill:string; path:string; matrix:DOMMatrix; index:number };
type MixedPage = { paths:Outline[]; bounds:Box; raster:string; paper:{width:number;height:number} };
const plans=new WeakMap<Blob,MixedPage>();
const svgNamespace='http://www.w3.org/2000/svg';
function tuple(value:unknown):number[] {
  if(numbers(value))return value;
  if(value instanceof Uint8Array || value instanceof Uint8ClampedArray || value instanceof Int8Array
      || value instanceof Uint16Array || value instanceof Int16Array || value instanceof Uint32Array
      || value instanceof Int32Array || value instanceof Float32Array || value instanceof Float64Array)
    return Array.from(value);
  return [];
}

// Accept opaque, filled outlines outside of clips, soft masks and groups.
// Bounds include the Bézier control polygon. Touching ink, an effect whose
// support is uncertain or a missing outline keeps the full composite.
function candidates(commands:Field[],glyphPaths:unknown[],height:number) {
  const paths:Outline[]=[];
  const indexes=new Set<number>();
  const boxes:Box[]=[];
  let state={matrix:new DOMMatrix([1,0,0,-1,0,height]),fill:'rgb(0,0,0)',plain:true};
  const stack:(typeof state)[]=[];
  let points=0;
  for(const [index,op] of commands.entries()){
    switch(op.type){
      case 'save':stack.push({...state});break;
      case 'restore': {
        const previous=stack.pop();
        if(!previous)return;
        state=previous;break;
      }
      case 'transform':state.matrix=state.matrix.multiply(new DOMMatrix(tuple(op.matrix)));break;
      case 'setFillColor':
        if(tuple(op.color).length!==3)return;
        state.fill='rgb('+tuple(op.color).map(v=>Math.round(v*255)).join(',')+')';break;
      case 'beginText':case 'endText':case 'beginPath':case 'endPath':case 'moveTo':
      case 'lineTo':case 'rectangle':case 'curveTo':case 'closePath':case 'fill':case 'stroke':break;
      case 'showGlyphRun': {
        if(!state.plain || op.renderingMode!==0)return;
        const glyphs=tuple(op.glyphs);
        if(glyphs.length%7)return;
        for(let i=0;i<glyphs.length;i+=7){
          const slot=itemAt(glyphs, i);
          if(!glyphPaths[slot])return;
          const data=tuple(glyphPaths[slot]);
          if(!data.length)continue;
          if((points+=data.length)>500000)return;
          const matrix=state.matrix.multiply(new DOMMatrix(glyphs.slice(i+1,i+7)));
          const box:Box={left:Infinity,top:Infinity,right:-Infinity,bottom:-Infinity};
          let path='';
          for(let j=0;j<data.length;){
            const code=itemAt(data, j++);
            const length=[2,2,6,0][code];
            if(length===undefined||j+length>data.length)return;
            path+='MLCZ'[code]+data.slice(j,j+length).join(' ');
            for(let k=j;k<j+length;k+=2){
              const p=matrix.transformPoint({x:itemAt(data, k),y:itemAt(data, k+1)});
              if(!Number.isFinite(p.x+p.y))return;
              box.left=Math.min(box.left,p.x);box.top=Math.min(box.top,p.y);
              box.right=Math.max(box.right,p.x);box.bottom=Math.max(box.bottom,p.y);
            }
            j+=length;
          }
          paths.push({matrix,fill:state.fill,path,index});boxes.push(box);
        }
        indexes.add(index);
        break;
      }
      // Unknown operations may change the graphics state until its restore.
      default:state.plain=false;
    }
  }
  if(paths.length&&!stack.length)return {paths,boxes,indexes};
  return undefined;
}

export async function preparePrintRegions(blob:Blob,prepared:PdfPreviewPage,resources:PdfRenderResources,
  canvas:HTMLCanvasElement,scale:number,signal:AbortSignal){
  const commands=prepared.renderOps;
  const width=Number(prepared.width),height=Number(prepared.height);
  if(!isList(commands)||!commands.every(isObject)||!commands.some(op=>op.type==='beginTransparencyGroup')||
      canvas.width*canvas.height>12582912 || !isObject(resources))return;
  const {glyphOffset,glyphVersion,glyphPaths}=resources;
  if(!finite(glyphOffset)||!finite(glyphVersion)||!isList(glyphPaths)||!glyphPaths.every(numbers))return;
  const runs=candidates(commands,glyphPaths,height);
  if(!runs)return;
  const surface=document.createElement('canvas');
  try{
    const page={...prepared,renderOps:commands.filter((_,i)=>!runs.indexes.has(i))};
    await renderPdfPageToCanvas({canvas: surface,
  page: page,
      renderResources: {glyphOffset,glyphVersion,glyphPaths},scale,devicePixelRatio:1,signal,
      browserRuntime:{window,document}});
    signal.throwIfAborted();
    const {width:w,height:h}=surface;
    const source=surface.getContext('2d');
    if(!source)return;
    const pixels=source.getImageData(0,0,w,h).data;
    let x1=w,y1=h,x2=0,y2=0;
    for(let y=0;y<h;y++)for(let x=0;x<w;x++){
      const k=(y*w+x)*4;
      // The replay surface starts transparent. White paint still covers
      // earlier glyphs and must participate in the overlap check.
      if(!pixels[k+3])continue;
      x1=Math.min(x1,x);y1=Math.min(y1,y);x2=Math.max(x2,x+1);y2=Math.max(y2,y+1);
    }
    if(x1>=x2||y1>=y2)return;
    // Include one pixel of background in the crop to avoid sampling a
    // clamped colour beyond the region at fractional print scales.
    x1=Math.max(0,x1-1);y1=Math.max(0,y1-1);x2=Math.min(w,x2+1);y2=Math.min(h,y2+1);
    if(runs.boxes.some(b=>b.left*scale<x2+1&&b.right*scale>x1-1&&b.top*scale<y2+1&&b.bottom*scale>y1-1))return;
    const region=document.createElement('canvas');
    region.width=x2-x1;region.height=y2-y1;
    const context=region.getContext('2d');
    if(!context)return;
    context.drawImage(surface,-x1,-y1);
    const bounds={left:x1/w,top:y1/h,right:x2/w,bottom:y2/h};
    const raster=region.toDataURL('image/png');
    if(raster.startsWith('data:image/png;'))
      plans.set(blob,{paths:runs.paths,bounds,raster,paper:{width,height}});
  }finally{
    surface.width=surface.height=0;
  }
}

// Keep the original preview and its save/cancel lifetime. The detached
// output contains only the retained outlines and the bounded image.
export function printSheet(sheet:HTMLElement,image:HTMLImageElement,blob:Blob){
  const mixed=plans.get(blob);
  if(!mixed)return sheet;
  const {paths,bounds,raster,paper}=mixed;
  sheet.dataset.pdfPrintRegion=JSON.stringify({bounds,paths:paths.length,ops:[...new Set(paths.map(p=>p.index))]});
  const copy=sheet.cloneNode(true);
  if(!(copy instanceof HTMLElement))return sheet;
  const width=Number.parseFloat(image.style.width), height=Number.parseFloat(image.style.height);
  const vector=document.createElementNS(svgNamespace,'svg');
  // Use the same positioned artwork as the whole-page preview. An extra
  // positioned wrapper can fragment onto the next printed page. SVG icons
  // in the workbench use logical sizes, so specify those locally as well.
  vector.style.cssText=image.style.cssText;
  vector.style.inlineSize=image.style.width;
  vector.style.blockSize=image.style.height;
  vector.style.display='block';
  vector.setAttribute('viewBox','0 0 '+paper.width+' '+paper.height);
  vector.setAttribute('width','100%');vector.setAttribute('height','100%');
  vector.setAttribute('preserveAspectRatio','none');
  for(const outline of paths){
    const path=document.createElementNS(svgNamespace,'path');
    path.setAttribute('d',outline.path);
    path.setAttribute('fill',outline.fill);
    path.setAttribute('transform',outline.matrix.toString());
    vector.append(path);
  }
  const part=document.createElement('img');
  part.src=raster;
  part.style.cssText=image.style.cssText;
  const center=(from:number,to:number,size:number)=>'calc(50% + '+((from+to-1)*size/2)+'px)';
  part.style.left=center(bounds.left,bounds.right,width);
  part.style.top=center(bounds.top,bounds.bottom,height);
  part.style.width=(bounds.right-bounds.left)*width+'px';
  part.style.height=(bounds.bottom-bounds.top)*height+'px';
  copy.querySelector('img')?.replaceWith(vector,part);
  return copy;
}
