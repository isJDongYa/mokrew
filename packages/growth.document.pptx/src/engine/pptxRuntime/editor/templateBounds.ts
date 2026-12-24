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
import { isList } from '@mokrew/contracts/field-values';
import type { PresentationDrawing, PresentationSnapshot } from '../presentationTypes.js';
import type { PlanConstraints } from './pageContinuation.js';
import type { PlanTarget } from './editPlan.js';
type Rect = { x: number; y: number; width: number; height: number };

function rectangle(value: Rect) {
  if (!value || ![value.x,value.y,value.width,value.height].every(Number.isSafeInteger) || value.width <= 0 || value.height <= 0) {
    throw new Error('模板区域必须是有效的 EMU 矩形。');
  }
  return value;
}

function extent(shape: PresentationDrawing): Rect {
  const { x,y,width,height } = rectangle(shape.bounds);
  const a = (shape.rotation ?? 0) * Math.PI / 180;
  const w = width*Math.abs(Math.cos(a)) + height*Math.abs(Math.sin(a));
  const h = height*Math.abs(Math.cos(a)) + width*Math.abs(Math.sin(a));
  return { x:x+(width-w)/2, y:y+(height-h)/2, width:w, height:h };
}

// The same slot geometry is used on every generated page. Check the original
// outer frame before changes. Fit and fill both retain its coordinates.
export function checkTemplateBounds(presentation: PresentationSnapshot['presentation'], constraints: PlanConstraints, plan: {sourceSlideId:string;targets:readonly PlanTarget[]}) {
  const { margins, safeArea, protectedAreas = [], fixedShapeIds = [] } = constraints;
  if (!margins && !safeArea && !protectedAreas.length && !fixedShapeIds.length) return [];
  const slide = presentation.slides.find(s=>s.id === plan.sourceSlideId);
  if (!slide) throw new Error('找不到模板页');
  const { width,height } = presentation.slideSize;
  const frame = rectangle(safeArea ?? { x:0, y:0, width,height });
  if (frame.x < 0 || frame.y < 0 || frame.x + frame.width > width || frame.y + frame.height > height ||
    !isList(protectedAreas) || !isList(fixedShapeIds) || fixedShapeIds.length > slide.elements.length ||
    protectedAreas.length > 256) throw new RangeError('模板安全区或不可移动区域无效。');
  const { left=0, right=0, top=0, bottom=0 } = margins ?? {};
  if (![left,right,top,bottom].every(v=>Number.isSafeInteger(v) && v>=0)) throw new RangeError('页边距应为非负 EMU 整数。');
  const box = rectangle({ x:frame.x+left,y:frame.y+top,width:frame.width-left-right,height:frame.height-top-bottom });
  const nodes = new Map(slide.elements.map(s=>[s.id,s]));
  const obstacles: Rect[] = protectedAreas.map(rectangle);
  for (const id of fixedShapeIds) {
    const fixed = nodes.get(id);
    if (!fixed) throw new Error('找不到固定对象 ' + id);
    obstacles.push(extent(fixed));
  }
  const conflicts: { reason: string; bounds: Rect; safeArea: Rect; alternatives: string[]; slideId: string;
    shapeId: string; type: string; slotIndex?: number }[] = [];
  for (const target of plan.targets) {
    const shape = nodes.get(target.shapeId);
    if (!shape) throw new Error('找不到模板对象 ' + target.shapeId);
    const bounds = extent(shape);
    const reason = fixedShapeIds.includes(target.shapeId) ? 'fixed-object'
      : bounds.x < box.x-.01 || bounds.y < box.y-.01 || bounds.x+bounds.width > box.x+box.width+.01 ||
        bounds.y+bounds.height > box.y+box.height+.01 ? 'outside-safe-area'
      : obstacles.some(item => bounds.x < item.x+item.width-.01 && bounds.x+bounds.width > item.x+.01 &&
          bounds.y < item.y+item.height-.01 && bounds.y+bounds.height > item.y+.01) ? 'protected-area' : undefined;
    if (reason) conflicts.push({ ...target, reason, bounds, safeArea:box, alternatives:['select-another-slot','change-layout'] });
  }
  return conflicts;
}
