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
import { isMatrix } from '@mokrew/contracts/pdf-values';
import { object, numbers, isList } from '@mokrew/contracts/field-values';
import { pdfHitPath } from './pdf-glyph-hit.js';
import type { Fields } from '@mokrew/contracts/field-values';

type Matrix=[number,number,number,number,number,number];
const matrix=(value:unknown): Matrix|undefined=>isMatrix(value) ? value : undefined;
const cap:CanvasLineCap[]=['butt','round','square'];
const join:CanvasLineJoin[]=['miter','round','bevel'];
const record=object;
export type PdfHitClip = { path:Path2D; rule:CanvasFillRule; transform:Matrix; bounds:[number,number,number,number]; points:number[] };
type Stroke={width:number;cap:CanvasLineCap;join:CanvasLineJoin;miter:number;dash:number[];phase:number};
export type PdfHitShape={ local:PdfHitClip; clips:PdfHitClip[]; fill:boolean; stroke?:Stroke; source:Fields };

function localPath(value:Fields,rule:unknown): PdfHitClip|undefined {
  if(!numbers(value.points))return;
  const parsed=pdfHitPath({points:value.points,rule});
  const transform=matrix(value.matrix);
  return parsed && transform ? {path:parsed.path,rule:parsed.rule,transform,bounds:parsed.bounds,points:value.points} : undefined;
}
export function pdfHitClips(value:unknown): PdfHitClip[] | undefined {
  if (!isList(value)) return;
  const clips:PdfHitClip[]=[];
  for (const raw of value) {
    const clip=record(raw), parsed=localPath(clip,clip.rule);
    if (!parsed) return;
    clips.push(parsed);
  }
  return clips;
}
export function pdfPointInClips(context:CanvasRenderingContext2D,clips:PdfHitClip[],x:number,y:number): boolean {
  context.save();
  try {
    return clips.every(clip=>{
      context.setTransform(...clip.transform);
      return context.isPointInPath(clip.path,x,y,clip.rule);
    });
  } finally { context.restore() }
}
export function pdfPathShapes(value:unknown): PdfHitShape[] {
  if (!isList(value)) return [];
  return value.toReversed().flatMap(candidate=>{
    const item=record(candidate);
    const path=localPath(item,item.fill);
    const clips=pdfHitClips(item.clips);
    if (!path || !clips) return [];
    const line=record(item.stroke);
    const stroke=typeof line.width==='number' && numbers(line.dash) ? {
      width:line.width,cap:cap[Number(line.cap)] ?? 'butt',join:join[Number(line.join)] ?? 'miter',
      miter:Number(line.miter)||10,dash:line.dash,phase:Number(line.phase)||0,
    } : undefined;
    return [{local:path,clips,fill:item.fill==='nonzero'||item.fill==='evenodd',...(stroke !== undefined && { stroke }),source:record(item.source)}];
  });
}

export function pdfPathAt(context:CanvasRenderingContext2D, shapes:PdfHitShape[], x:number,y:number, cssScale:number): Fields|undefined {
  function inside(item:PdfHitClip) {
    context.setTransform(...item.transform);
    return context.isPointInPath(item.path,x,y,item.rule);
  }
  context.save();
  try {
    for (const shape of shapes) {
      if (!shape.clips.every(inside)) continue;
      if (shape.fill && inside(shape.local)) return shape.source;
      const line=shape.stroke;
      if (!line) continue;
      context.setTransform(...shape.local.transform);
      const [a,b,c,d]=shape.local.transform;
      context.lineWidth=line.width || 1/(Math.max(.01,Math.hypot(a,b),Math.hypot(c,d))*Math.max(.01,cssScale));
      context.lineCap=line.cap;
      context.lineJoin=line.join;
      context.miterLimit=line.miter;
      context.setLineDash(line.dash);
      context.lineDashOffset=line.phase;
      if (context.isPointInStroke(shape.local.path,x,y)) return shape.source;
    }
  } finally { context.restore(); }
  return undefined;
}
