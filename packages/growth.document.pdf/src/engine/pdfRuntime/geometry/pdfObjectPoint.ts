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
import { isMatrix, isPair } from '@mokrew/contracts/pdf-values';
import type { PdfHitClip, PdfPathHit, PdfImageResourceSnapshot } from '../pdfTypes.js';
import { invertPdfMatrix } from './pdfGeometry.js';

type Point = readonly [number,number];
type Path = Pick<PdfPathHit, 'points' | 'matrix' | 'clips' | 'fill' | 'stroke'>;
type Image = Pick<PdfImageResourceSnapshot, 'transform' | 'opacity' | 'hitClips'>;

export type PdfObjectHitContext = Pick<CanvasRenderingContext2D,
  'save'|'restore'|'resetTransform'|'beginPath'|'moveTo'|'lineTo'|'bezierCurveTo'|'closePath'|
  'lineWidth'|'lineJoin'|'lineCap'|'miterLimit'|'lineDashOffset'|'setLineDash'> & {
    isPointInPath(x:number,y:number,rule:PdfHitClip['rule']):boolean;
    isPointInStroke(x:number,y:number):boolean;
  };

function local([x,y]:Point,matrix:readonly number[] | undefined):Point|undefined {
  if (!matrix || matrix.length!==6) return;
  const inverse=invertPdfMatrix(matrix);
  if(!inverse)return;
  const [a,b,c,d,e,f]=inverse;
  const u=a*x+c*y+e,v=b*x+d*y+f;
  if(Number.isFinite(u) && Number.isFinite(v))return [u,v];
  return undefined;
}

// The interpreter records the same compact paths for the screen and the AST.
// Work in each path's local coordinates, including under shear or anisotropic scale.
function replay(context:PdfObjectHitContext,points:number[]) {
  context.beginPath();
  for(let i=0;i<points.length;){
    switch(points[i++]) {
      case 0: {
        const coords=points.slice(i,i+2);
        if (!isPair(coords)) return false;
        context.moveTo(...coords);
        i+=coords.length;
        break;
      }
      case 1: {
        const coords=points.slice(i,i+2);
        if (!isPair(coords)) return false;
        context.lineTo(...coords);
        i+=coords.length;
        break;
      }
      case 2: {
        const coords=points.slice(i,i+6);
        if (!isMatrix(coords)) return false;
        context.bezierCurveTo(...coords);
        i+=coords.length;
        break;
      }
      case 3: context.closePath(); break;
      default: return false;
    }
  }
  return points.length>0;
}

export function pdfObjectPoint(context:PdfObjectHitContext,point:Point,item:Path|Image) {
  const clips='points' in item ? item.clips : item.hitClips;
  if(clips===null)return false;
  context.save();
  try {
    context.resetTransform();
    for(const clip of clips??[]) {
      const p=local(point,clip.matrix);
      if(!p || !replay(context,clip.points) || !context.isPointInPath(p[0],p[1],clip.rule))return false;
    }
    if(!('points' in item)) {
      const p=local(point,item.transform);
      return !!p && (item.opacity??1)>0 && p[0]>=0 && p[1]>=0 && p[0]<=1 && p[1]<=1;
    }
    const p=local(point,item.matrix);
    if(!p || !replay(context,item.points))return false;
    if(item.fill && context.isPointInPath(p[0],p[1],item.fill))return true;
    const stroke=item.stroke;
    if(!stroke)return false;
    const [a=0,b=0,c=0,d=0]=item.matrix;
    context.lineWidth=stroke.width || 1/Math.max(.01,Math.hypot(a,b),Math.hypot(c,d));
    context.lineCap=stroke.cap;
    context.lineJoin=stroke.join;
    context.miterLimit=stroke.miter||10;
    context.setLineDash(stroke.dash);
    context.lineDashOffset=stroke.phase||0;
    return context.isPointInStroke(p[0],p[1]);
  } finally { context.restore(); }
}
