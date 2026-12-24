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
import { isBox } from '@mokrew/contracts/pdf-values';
import type {CanvasEnvironment} from '@mokrew/contracts/environment';
import type {Canvas} from '@napi-rs/canvas';
import {gltfPreviewGeometry,stepPreviewGeometry} from './pdfModelGeometry.js';
import {u3dPreviewGeometry} from './pdfU3dGeometry.js';
import type {U3dNodeView} from './pdfU3dGeometry.js';
import {pdfStaticModelLighting} from './pdfModelLights.js';
import type {Vector3} from './pdfModelGeometry.js';
import {applyPdfModelCuts,cross3,dot3,subtract3} from './pdfModelCrossSections.js';
import {paintPdfModelMeasurements} from './pdfModelMeasurePaint.js';
import {modelSilhouetteEdges} from './pdfModelOutline.js';
import type {ModelCut,ModelMeasure,ModelRenderMode,pdfModelGeospatial,pdfModelUnits} from './pdfModelViewDetails.js';
import type {PdfModelAnimation} from './pdfModelTimeline.js';

type Projection = { type?:string; clipping?:string; near?:number; far?:number; fieldOfView?:number;
  perspectiveScale?:string|number; orthographicScale?:number; orthographicBehavior?:string };
export type Preview3dSource = { bytes:Buffer; format:'glTF'|'STEP'|'U3D'; scene?:number; box?:number[]; transparent?:boolean;
  units?:ReturnType<typeof pdfModelUnits>; geospatial?:ReturnType<typeof pdfModelGeospatial>; animation?:PdfModelAnimation;
  view?:{name?:string; matrixSource?:string; cameraToWorld?:number[]; u3dPath?:string[]; projection?:Projection;
    backgroundColor?:number[]; renderingMode?:string; overlayRef?:string;
    cuts?:ModelCut[]; measurements?:ModelMeasure[]; nodes?:U3dNodeView[]; lightingScheme?:string; renderMode?:ModelRenderMode} };
const clamp=(value:number)=>Math.max(0,Math.min(1,value));
const vec=(values:number[],start=0):Vector3=>[itemAt(values,start),itemAt(values,start+1),itemAt(values,start+2)];

function inverseCamera(matrix:number[]) {
  if(matrix.length!==12 || !matrix.every(Number.isFinite)) throw new Error('Invalid PDF camera matrix');
  const x=vec(matrix,0),y=vec(matrix,3),z=vec(matrix,6),origin=vec(matrix,9);
  const inverse=[cross3(y,z),cross3(z,x),cross3(x,y)] as const;
  const determinant=dot3(x,inverse[0]);
  if(Math.abs(determinant)<1e-10) throw new Error('Degenerate PDF camera matrix');
  return (point:Vector3):Vector3=>{
    const q=subtract3(point,origin);
    return [dot3(q,inverse[0])/determinant,dot3(q,inverse[1])/determinant,dot3(q,inverse[2])/determinant];
  };
}
function surfaceColor(color:Vector3, intensity=1, linear=false): string {
  const presented=color.map(value=>{
    const component=clamp(value*intensity);
    return Math.round(255*(linear ? component<=0.0031308?12.92*component:1.055*component**(1/2.4)-0.055 : component));
  });
  return `rgb(${presented.join(',')})`;
}
function slab(points:Vector3[],level:number,keepAbove:boolean):Vector3[] {
  if(!points.length || !Number.isFinite(level)) return points;
  const kept=(p:Vector3)=>keepAbove ? p[2]>=level : p[2]<=level;
  const crossing=(a:Vector3,b:Vector3):Vector3=>{
    const t=(level-a[2])/(b[2]-a[2]);
    return [a[0]+(b[0]-a[0])*t,a[1]+(b[1]-a[1])*t,level];
  };
  if(points.length===2) {
    const [a,b]=points;
    if (!a || !b) return [];
    if(kept(a)) return [a,kept(b)?b:crossing(a,b)];
    return kept(b)?[crossing(a,b),b]:[];
  }
  const result:Vector3[]=[];
  let previous=points.at(-1);
  if (!previous) return [];
  for(const point of points) {
    if(kept(previous)!==kept(point)) result.push(crossing(previous,point));
    if(kept(point)) result.push(point);
    previous=point;
  }
  return result;
}
function axisScale(value:string|number|undefined,w:number,h:number,unit:number,fallback:number):number {
  switch(value) {
    case 'W':return w;
    case 'H':return h;
    case 'Min':return Math.min(w,h);
    case 'Max':return Math.max(w,h);
    case 'Absolute':return unit;
    default:return typeof value==='number' && value>0 ? value*unit : fallback;
  }
}

type RenderOverlay = (ref:string,width:number,height:number,scale:number)=>Promise<Canvas>;

export async function renderPdfInitialModelView(source:Preview3dSource,drawing:CanvasEnvironment,signal:AbortSignal,elapsed=0,
    renderOverlay?:RenderOverlay) {
  if (!Number.isFinite(elapsed) || elapsed<0) throw new RangeError('Invalid PDF model animation time');
  signal.throwIfAborted();
  const u3dPath=source.view?.u3dPath;
  if (source.view?.matrixSource==='U3D' && (source.format!=='U3D' || !u3dPath?.length)) throw new Error('Invalid PDF U3D camera path');
  const geometry=source.format==='glTF' ? gltfPreviewGeometry(source.bytes,source.scene,source.animation,elapsed)
    : source.format==='U3D' ? u3dPreviewGeometry(source.bytes,signal,source.view?.nodes,source.animation,elapsed,u3dPath) : stepPreviewGeometry(source.bytes);
  if(!geometry.primitives.length && !geometry.hiddenByView) throw new Error('No supported geometry in PDF model');
  signal.throwIfAborted();
  const dims:[number,number]=isBox(source.box) ? [Math.abs(source.box[2]-source.box[0]),Math.abs(source.box[3]-source.box[1])] : [160,100];
  const boxWidth=Math.max(1,dims[0]);
  const boxHeight=Math.max(1,dims[1]);
  const unit=Math.min(640/boxWidth,430/boxHeight);
  const width=Math.max(16,Math.round(boxWidth*unit));
  const height=Math.max(16,Math.round(boxHeight*unit));
  const declared=u3dPath ? geometry.camera : source.view?.cameraToWorld;
  const fallback=geometry.camera;
  const camera=declared??fallback;
  const worldToView=camera ? inverseCamera(camera) : (point:Vector3):Vector3=>[point[0]+point[2]*0.36,point[1]+point[2]*0.27,point[2]];
  const lighting=source.format==='U3D' ? pdfStaticModelLighting(source.view?.lightingScheme,worldToView) : undefined;
  const projection=source.view?.projection;
  const perspective=!!camera && projection?.type!=='O';
  const near=projection?.clipping==='XNF' ? Math.max(perspective?1e-5:0,projection.near??0) : perspective?1e-5:Number.NEGATIVE_INFINITY;
  const far=projection?.clipping==='XNF' ? projection.far??Number.POSITIVE_INFINITY : Number.POSITIVE_INFINITY;
  let x0=Number.POSITIVE_INFINITY,y0=x0,x1=Number.NEGATIVE_INFINITY,y1=x1;
  const cuts=source.view?.cuts ?? [];
  const candidates=applyPdfModelCuts(geometry.primitives,cuts,signal).flatMap((item,i)=>{
    if(i%1024===0) signal.throwIfAborted();
    const viewPoints=item.points.map(worldToView);
    let front=true;
    if (!item.line && !item.cutOverlay) {
      const [a,b,c]=viewPoints;
      if (!a || !b || !c) return [];
      const normal=cross3(subtract3(b,a),subtract3(c,a));
      front=(perspective ? dot3(normal,a) : normal[2])<0;
    }
    const points=slab(slab(viewPoints,near,true),far,false);
    if(points.length<(item.line?2:3)) return [];
    const rings=item.rings?.map(ring=>slab(slab(ring.map(worldToView),near,true),far,false)).filter(ring=>ring.length>=3);
    const depth=points.reduce((sum,point)=>sum+point[2],0)/points.length;
    return [{...item,points,rings,depth,front}];
  });
  const transformed=candidates.filter(item=>item.side==='front' ? item.front : item.side==='back' ? !item.front : true);
  for (const {points} of transformed) {
    for(const [x,y] of points) { x0=Math.min(x0,x); x1=Math.max(x1,x); y0=Math.min(y0,y); y1=Math.max(y1,y); }
  }
  transformed.sort((a,b)=>b.depth-a.depth);
  if(!transformed.length && !cuts.length && !geometry.hiddenByView) throw new Error('The initial PDF model view clips all supported geometry');
  const fov=Math.max(1,Math.min(179,projection?.fieldOfView??(u3dPath ? 90 : 45)));
  const focal=axisScale(projection?.perspectiveScale,width,height,unit,width)/2/Math.tan(fov*Math.PI/360);
  const fit=transformed.length ? Math.min(width*.82/Math.max(1e-5,x1-x0),height*.82/Math.max(1e-5,y1-y0)) : 1;
  const scale=camera ? (projection?.orthographicScale??1)*axisScale(projection?.orthographicBehavior,width,height,unit,unit) : fit;
  const xCenter=camera || !transformed.length ? 0 : (x0+x1)/2;
  const yCenter=camera || !transformed.length ? 0 : (y0+y1)/2;
  const {createCanvas}=await drawing.context();
  const canvas=createCanvas(width,height);
  const context=canvas.getContext('2d');
  const back:Vector3=source.view?.backgroundColor?.length===3 ? vec(source.view.backgroundColor) : [0.94,0.96,0.98];
  if (!source.transparent || source.view?.backgroundColor) {
    context.fillStyle=surfaceColor(back);
    context.fillRect(0,0,width,height);
  }
  context.lineJoin='round';
  context.lineCap='round';
  const viewMode=source.view?.renderMode??{type:source.view?.renderingMode??'Solid'};
  const silhouetteMode=(type:string)=>['Illustration','SolidOutline','ShadedIllustration'].includes(type);
  const silhouette=(silhouetteMode(viewMode.type) || transformed.some(item=>item.renderMode && silhouetteMode(item.renderMode.type)))
    ? modelSilhouetteEdges(candidates,signal) : undefined;
  const projected=([x,y,z]:Vector3):[number,number]=>{
    const factor=perspective ? focal/z : scale;
    return [width/2+(x-xCenter)*factor,height/2-(y-yCenter)*factor];
  };
  for(const [i,primitive] of transformed.entries()) {
    if(i%1024===0) signal.throwIfAborted();
    const points=primitive.points.map(projected);
    context.beginPath();
    const trace=(path:[number,number][])=>{
      path.forEach(([x,y],index)=>index ? context.lineTo(x,y) : context.moveTo(x,y));
      if(!primitive.line) context.closePath();
    };
    if (primitive.rings) primitive.rings.forEach(ring=>trace(ring.map(projected)));
    else trace(points);
    const color=primitive.color??[0.1,0.34,0.53];
    const mode=primitive.cutTransparent ? {...viewMode,type:'Transparent'} : primitive.renderMode??viewMode;
    const transparent=mode.type==='Transparent' || mode.type==='TransparentWireframe';
    const wireframe=mode.type==='Wireframe' || mode.type==='ShadedWireframe';
    const outlined=mode.type==='SolidWireframe' || mode.type==='TransparentWireframe';
    const opacity=primitive.opacity??1;
    context.save();
    if(primitive.cutOverlay==='plane') {
      context.globalAlpha=opacity;
      context.globalCompositeOperation='lighter';
      context.fillStyle=surfaceColor(color);
      context.fill();
    } else if (primitive.cutOverlay==='cap') {
      context.fillStyle=surfaceColor(color);
      context.fill('evenodd');
    } else if(primitive.line || wireframe) {
      if (opacity<1) context.globalCompositeOperation='lighter';
      context.globalAlpha=opacity;
      const edge:Vector3=mode.type==='Wireframe' && !primitive.cutOverlay
        ? mode.edgeColor ?? (primitive.line ? color : [0,0,0]) : color;
      context.strokeStyle=surfaceColor(edge,1,edge===color && !!primitive.color && !primitive.cutOverlay);
      context.lineWidth=2;
      context.stroke();
    } else {
      const [a,b,c]=primitive.points;
      if (!a || !b || !c) continue;
      const normal=cross3(subtract3(b,a),subtract3(c,a));
      context.globalAlpha=opacity*(transparent ? mode.opacity??.5 : 1);
      if (context.globalAlpha<1) context.globalCompositeOperation='lighter';
      if (mode.type==='Illustration') {
        context.fillStyle=surfaceColor(mode.faceColor??back);
      } else if (lighting) {
        context.fillStyle=surfaceColor(lighting(normal,color),1,!!primitive.color);
      } else {
        const magnitude=Math.hypot(...normal)||1;
        const light=0.68+0.32*Math.abs(dot3(normal,[0.2,0.4,0.89]))/magnitude;
        context.fillStyle=surfaceColor(color,light,!!primitive.color);
      }
      context.fill();
      if (outlined || silhouetteMode(mode.type)) {
        context.globalAlpha=opacity;
        context.globalCompositeOperation=opacity<1 ? 'lighter' : 'source-over';
        context.strokeStyle=surfaceColor(mode.edgeColor??[0,0,0]);
        context.lineWidth=2;
        if (!outlined && silhouette) {
          context.beginPath();
          for (const [index,first] of primitive.points.entries()) {
            const next=(index+1)%points.length;
            if (!silhouette(primitive.node,first,itemAt(primitive.points, next),mode.crease??45)) continue;
            context.moveTo(...itemAt(points, index));
            context.lineTo(...itemAt(points, next));
          }
        }
        context.stroke();
      }
    }
    context.restore();
  }
  const visibleMeasurements=(source.view?.measurements??[]).filter(measure=>
    [measure.node1,measure.node2].every(name=>!name || geometry.visibleNodes?.has(name)));
  const measurements=paintPdfModelMeasurements(context,visibleMeasurements,point=>{
    const cameraPoint=worldToView(point);
    return cameraPoint[2]>=near && cameraPoint[2]<=far ? projected(cameraPoint) : undefined;
  },surfaceColor,unit);
  if (renderOverlay && source.view?.overlayRef && camera && projection?.type==='O' && scale>0 && Number.isFinite(scale)) {
    const overlay=await renderOverlay(source.view.overlayRef,width,height,scale);
    signal.throwIfAborted();
    context.drawImage(overlay,0,0);
  }
  return { image:canvas.toBuffer('image/png').toString('base64'), width,height,
    format:source.format, name:source.view?.name, projection:projection?.type,
    initialCamera:declared?'document':fallback?'asset':'fitted',
    renderedPrimitives:transformed.filter(item=>!item.cutOverlay).length,
    ...(cuts.length ? {sectionCount:cuts.length} : {}),...(measurements.length ? {measurements} : {}),
    ...(source.units ? {units:source.units} : {}),...(source.geospatial ? {geospatial:source.geospatial} : {}),
    ...(geometry.animation ? {animation:geometry.animation} : {}) };
}
