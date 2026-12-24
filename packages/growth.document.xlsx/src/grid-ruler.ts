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
import type {CanvasEnvironment} from '@mokrew/contracts/environment';
import {resolveSheetFont} from '@mokrew/xlsx-shared/text-layout';

type Typeface={name?:string;size?:number;bold?:boolean;italic?:boolean};
type Canvas=Awaited<ReturnType<CanvasEnvironment['context']>>;

// Preserve 96 dpi coordinates for documents and paper. The macOS worksheet
// ruler advances 1.2 logical pixels per point. It measures Normal on a
// 180-tick/inch grid before converting the digit width to screen units.
const pointsPerInch=72;
const ticksPerInch=180;
const pixelsPerPoint=1.2;
const pixelsPerTick=pixelsPerPoint*pointsPerInch/ticksPerInch;
const scale=pixelsPerPoint*pointsPerInch/96;

export function macGridRuler(canvas:Canvas) {
  const ctx=canvas.createCanvas(1,1).getContext('2d');
  const exists=(name:string)=>canvas.GlobalFonts?.has(name)??true;
  const fallback=exists('Songti SC')?'Songti SC':'Arial';
  const cache=new WeakMap<Typeface,{scale:number;digitWidth:number;minimumHeight:number}>();
  return (normal?:Typeface)=>{
    if(!normal?.size||normal.size<=0||!Number.isFinite(normal.size))return;
    const known=cache.get(normal);if(known)return known;
    const size=Math.round(normal.size*ticksPerInch/pointsPerInch);
    const requested=normal.name||'Calibri';
    const substitutes=requested.toLowerCase()==='calibri'?['Arial',fallback]:[fallback,'Arial'];
    const {family}=resolveSheetFont(requested,exists,substitutes);
    const style=(normal.italic?'italic ':'')+(normal.bold?'bold ':'')+size+'px ';
    ctx.font=style+JSON.stringify(family);
    const width=Math.max(...Array.from('0123456789',c=>ctx.measureText(c).width));
    if(!Number.isFinite(width)||width<=0)return;
    const line=ctx.measureText('0');
    // A standard-height row allows for both the Normal font and fallback
    // glyphs. Explicit row heights are never grown to fit this line.
    ctx.font=style+JSON.stringify(fallback);
    const alternate=ctx.measureText('表');
    const height=Math.max(line.fontBoundingBoxAscent+line.fontBoundingBoxDescent,
      alternate.fontBoundingBoxAscent+alternate.fontBoundingBoxDescent);
    const metric={scale,digitWidth:Math.max(1,Math.round(width))*pixelsPerTick,
      minimumHeight:Number.isFinite(height)?height*pixelsPerTick:0};
    cache.set(normal,metric);
    return metric;
  };
}
