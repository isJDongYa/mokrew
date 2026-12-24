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
import { object } from '@mokrew/contracts/field-values';
import type { WordFloatingPlacement } from './word-floating-layout.js';

// A hairline border is snapped to one native pixel by Blink. The window's
// reported pixel ratio can instead be the compositor's emulated output ratio.
// Sample once per display change, outside paragraph and table measurement.
let measuredGrid: { ratio: number; scale: number } | undefined;
export function wordDeviceScale(): number {
  const ratio = window.devicePixelRatio || 1;
  if (measuredGrid?.ratio === ratio) return measuredGrid.scale;
  const probe = document.createElement('div');
  probe.style.cssText = 'position:fixed;visibility:hidden;pointer-events:none;border-top:.01px solid;contain:strict';
  document.body.append(probe);
  const pixel = parseFloat(getComputedStyle(probe).borderTopWidth);
  probe.remove();
  const scale = pixel > 0 ? Math.round(100000 / pixel) / 100000 : ratio;
  measuredGrid = { ratio, scale };
  return scale;
}

type Decision = { reason: string; nodeId: string; available: number; required: number; column: number };
type Placement = { id:string; x:number; y:number; width:number; height:number; anchorParagraph:string;
  behind:boolean; z:number; horizontal:string; vertical:string; wrap:string; locked:boolean; displacement:number };
type PaperDetails = { decisions: Decision[]; objects:Placement[]; notesHeight:number; bodyHeight:number };
const pages = new WeakMap<HTMLElement,PaperDetails>();

function details(page:HTMLElement) {
  let entry=pages.get(page);
  if (!entry) {
    entry={decisions:[],objects:[],notesHeight:0,bodyHeight:0};
    pages.set(page,entry);
  }
  return entry;
}

export function recordWordBreak(page:HTMLElement, reason:string, nodeId:string, column:number, required:number, available:number) {
  const events=details(page).decisions;
  if (events.length<128)events.push({reason,nodeId,column,required,available:Math.max(0,available)});
}

export function recordWordPageUsage(page:HTMLElement, bodyHeight:number, notesHeight:number) {
  const entry=details(page);
  entry.notesHeight=notesHeight;
  entry.bodyHeight=bodyHeight;
}

export function recordWordPlacement(page:HTMLElement, placement:WordFloatingPlacement) {
  const {id, x,y,width,height,anchor,anchorParagraph,displacement}=placement;
  const axis=(value:unknown,fallback:string)=>String(object(value).relativeFrom ?? fallback);
  const objects=details(page).objects;
  if (objects.length<256) objects.push({id,x,y,width,height,anchorParagraph,behind:anchor.behindText===true,
    z:Number(anchor.relativeHeight)||0, horizontal:axis(anchor.horizontal,'column'),
    vertical:axis(anchor.vertical,'paragraph'), wrap:String(anchor.wrap ?? 'none'), locked:anchor.locked===true,
    displacement:displacement ?? 0});
}

// Read the paginator's actual dimensions, not a scaled or virtualized DOM rect.
export function wordPageMetrics(page:HTMLElement) {
  const entry=pages.get(page);
  if (!entry)return;
  const [top,right,bottom,left]=['top','right','bottom','left'].map(side=>parseFloat(page.style.getPropertyValue('--page-'+side)) || 0);
  return {...entry,top,right,bottom,left};
}
