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
import { itemAt, finite, isObject } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Point = {x:number;y:number};
type Anchor = {position:number; edge:number};
export type PdfGuidePositions = {x:number[]; y:number[]};
type PdfGeometryPreferences = {unit:'pt'|'mm'; tolerance:number; release:number};
const svg='http://www.w3.org/2000/svg';
const defaults:PdfGeometryPreferences={unit:'pt',tolerance:5,release:9};
const key=(app:Workbench)=>app.storage(':pdf-geometry');

export function pdfGeometryPreferences(app:Workbench):PdfGeometryPreferences {
  try {
    const saved:unknown=JSON.parse(localStorage.getItem(key(app)) ?? 'null');
    if (isObject(saved) && (saved.unit==='pt' || saved.unit==='mm') && finite(saved.tolerance) && finite(saved.release)
      && saved.tolerance>=0 && saved.release>=saved.tolerance && saved.release<=40) return {unit:saved.unit,tolerance:saved.tolerance,release:saved.release};
  } catch { /* Reset invalid or obsolete saved settings. */ }
  return defaults;
}

export function savePdfGeometryPreferences(app:Workbench,preferences:PdfGeometryPreferences):void {
  localStorage.setItem(key(app),JSON.stringify(preferences));
}

export function pdfAlignmentGuides(surface:HTMLElement, neighbors:Point[][], baselines:PdfGuidePositions,
  preferences:()=>PdfGeometryPreferences, signal:AbortSignal) {
  const guides=document.createElementNS(svg,'svg');
  guides.classList.add('pdf-alignment-guides');
  guides.setAttribute('aria-hidden','true');
  guides.setAttribute('viewBox','0 0 1000 1000');
  guides.setAttribute('preserveAspectRatio','none');
  const vertical=document.createElementNS(svg,'line');
  const horizontal=document.createElementNS(svg,'line');
  const samples=(points:Point[],axis:'x'|'y')=>{
    const coordinates=points.map(point=>point[axis]);
    const start=Math.min(...coordinates),end=Math.max(...coordinates);
    return [start,(start+end)/2,end];
  };
  const xPositions=[...new Set([0,.5,1,...neighbors.flatMap(points=>samples(points,'x')),...baselines.x])];
  const yPositions=[...new Set([0,.5,1,...neighbors.flatMap(points=>samples(points,'y')),...baselines.y])];
  let priorX:Anchor|undefined,priorY:Anchor|undefined;
  function nearest(points:number[],positions:number[],size:number,settings:PdfGeometryPreferences,prior?:Anchor):Anchor|undefined {
    if (settings.tolerance<=0) return;
    if (prior && Math.abs(itemAt(points, prior.edge)-prior.position)*size<=settings.release) return prior;
    let result:Anchor|undefined;
    let distance=settings.tolerance;
    for (const position of positions) for (const [edge,value] of points.entries()) {
      const difference=Math.abs(position-value)*size;
      if (difference>distance) continue;
      result={position,edge};
      distance=difference;
    }
    return result;
  }
  function clear():void {
    guides.remove();
    priorX=priorY=undefined;
  }
  signal.addEventListener('abort',clear,{once:true});
  return {
    snap(points:Point[],movingBaselines?:PdfGuidePositions):Point {
      const x=[...samples(points,'x'),...(movingBaselines?.x ?? [])];
      const y=[...samples(points,'y'),...(movingBaselines?.y ?? [])];
      const settings=preferences();
      priorX=nearest(x,xPositions,surface.clientWidth,settings,priorX);
      priorY=nearest(y,yPositions,surface.clientHeight,settings,priorY);
      if (!priorX && !priorY) { clear(); return {x:0,y:0} }
      if (priorX) {
        const pos=String(priorX.position*1000);
        for (const [key,value] of Object.entries({x1:pos,x2:pos,y1:'0',y2:'1000'})) vertical.setAttribute(key,value);
      }
      if (priorY) {
        const pos=String(priorY.position*1000);
        for (const [key,value] of Object.entries({x1:'0',x2:'1000',y1:pos,y2:pos})) horizontal.setAttribute(key,value);
      }
      guides.replaceChildren(...(priorX?[vertical]:[]),...(priorY?[horizontal]:[]));
      if (!guides.isConnected) surface.append(guides);
      return {x:priorX?priorX.position-itemAt(x, priorX.edge):0,y:priorY?priorY.position-itemAt(y, priorY.edge):0};
    },
    clear,
  };
}
