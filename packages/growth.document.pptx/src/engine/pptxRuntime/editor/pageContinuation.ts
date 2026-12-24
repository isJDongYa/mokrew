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
import type { PresentationSlide, PresentationDrawing, PresentationEdit } from '../presentationTypes.js';
import type { PlanTarget } from './editPlan.js';
type Rect = PresentationDrawing['bounds'];
export type PlanConstraints = {
  minFontSize?:number; minScale?:number; maxScale?:number; maxHeight?:number; maxLines?:number;
  margins?: Partial<Record<'left'|'right'|'top'|'bottom',number>>; safeArea?:Rect; protectedAreas?:readonly Rect[];
  fixedShapeIds?: readonly string[]; focalPoint?:PresentationEdit['focalPoint'];
};
export type LayoutBox = {
  shapeId:string; cellId?:string; measured:boolean; truncated?:boolean; columns:number; rotated?:boolean;
  lines:readonly Line[]; lineCount:number; sizes:readonly number[]; scale:number; requiredHeight:number;
  overflow:{x:number;y:number}; clippedRanges:readonly {start:number;end:number}[];
};
export type ParagraphLayout = Pick<LayoutBox, 'measured' | 'truncated' | 'columns' | 'rotated' | 'lines' | 'overflow' | 'requiredHeight'>;
export type PageLayout = {changes: readonly {slideId:string; after:LayoutBox}[]};
type Line = { paragraph: number; bounds: { y: number; height: number } };
type Unit = { start: number; end: number; lines: number; top: number; bottom: number; number?: number };

export function continuationPolicy(slide: PresentationSlide, shape: PresentationDrawing) {
  const timing = !!(slide.activeTiming || slide.animations?.length);
  const policy = { notes: 'repeat', timing: timing ? 'review' : 'none', section: 'inherit', otherShapes: 'repeat' };
  const conflicts: { reason: string; slideId: string; shapeId: string }[] = [];
  if (timing) conflicts.push({ reason: 'timing-targets', slideId: slide.id, shapeId: shape.id });
  if (slide.comments?.length || slide.modernComments?.length) {
    conflicts.push({ reason: 'review-anchors', slideId: slide.id, shapeId: shape.id });
  }
  return { policy, conflicts };
}

// Split only at native paragraph boundaries. Keep nested levels with the
// parent item. A copied list carries its original numbering across the break.
export function paragraphPages(slide: PresentationSlide, shape: PresentationDrawing, options: {maxHeight?:number; maxLines?:number}, box: ParagraphLayout | undefined) {
  const { policy, conflicts } = continuationPolicy(slide, shape);
  const rows = shape.textBody?.paragraphs ?? [];
  const { maxLines = 256, maxHeight = shape.bounds.height } = options;
  if (shape.type !== 'shape' || !rows.length || !Number.isSafeInteger(maxLines) || maxLines < 1 ||
    !Number.isSafeInteger(maxHeight) || maxHeight <= 0) throw new Error('需要指定原生文字框和有效的续页行数或高度。');
  const blocked = (reason: string, paragraph = 0) => ({ conflicts: [{ reason, paragraph, shapeId: shape.id }], policy });
  if (conflicts.length) return { conflicts, policy };
  if (!box?.measured || box.truncated || box.columns !== 1 || box.rotated || shape.rotation || box.overflow.x > 0) {
    return blocked('requires-manual-layout');
  }
  const lines = box.lines;
  const blocks: Unit[] = [];
  let last: { type: string; value: number } | undefined;
  for (const [index, paragraph] of rows.entries()) {
    if (paragraph.runs.some(run => run.math)) return blocked('equation', index);
    const group = lines.filter(line => line.paragraph === index);
    if (!group.length) return blocked('no-measured-line', index);
    const lastBounds = itemAt(group, group.length - 1).bounds;
    const top = itemAt(group, 0).bounds.y, bottom = lastBounds.y + lastBounds.height;
    if ((paragraph.level ?? 0) > 0 && blocks.length) {
      const block = itemAt(blocks, blocks.length - 1);
      block.end = index + 1;
      block.bottom = bottom;
      block.lines += group.length;
      continue;
    }
    const bullet = paragraph.bullet;
    if (bullet?.kind === 'number' && 'type' in bullet) {
      const value: number = bullet.explicitStart ?? (last && last.type === bullet.type ? last.value + 1 : bullet.startAt ?? 1);
      last = { type: bullet.type ?? '', value };
    } else last = undefined;
    blocks.push({ start: index, end: index + 1, top, bottom, lines: group.length,
      ...(last && bullet && (!('explicitStart' in bullet) || bullet.explicitStart === undefined) ? { number: last.value } : {}) });
  }
  const insets = Math.max(0, box.requiredHeight - (itemAt(blocks, blocks.length - 1).bottom - itemAt(blocks, 0).top));
  const fits = (unit: Unit) => unit.lines <= maxLines && unit.bottom - unit.top + insets <= maxHeight + 1;
  const pages: Unit[] = [];
  for (const block of blocks) {
    if (!fits(block)) return blocked('indivisible-paragraph', block.start);
    const page = pages.at(-1);
    const joined = page && { ...page, end: block.end, bottom: block.bottom, lines: page.lines + block.lines };
    if (joined && fits(joined)) pages[pages.length - 1] = joined;
    else pages.push(block);
  }
  return { pages, policy, maxHeight, maxLines, expectedCount: rows.length };
}

export function checkConstraints(targets: readonly PlanTarget[], constraints: PlanConstraints, layout: PageLayout) {
  const { minFontSize, minScale, maxScale, maxLines, maxHeight } = constraints;
  if ([minFontSize, minScale, maxScale, maxLines, maxHeight].some(n => n !== undefined && (!Number.isFinite(n) || n <= 0))
      || minScale !== undefined && minScale > 1 || maxScale !== undefined && minScale !== undefined && maxScale < minScale || maxLines !== undefined && !Number.isInteger(maxLines)) throw new RangeError('排版约束值无效。');
  const conflicts: { reason: string; measured: LayoutBox | undefined; alternatives: string[]; slideId: string;
    shapeId: string; type: string; slotIndex?: number }[] = [];
  for (const target of targets) {
    if (target.type !== 'shape') continue;
    const found = layout.changes.find(item => item.slideId === target.slideId &&
      item.after.shapeId === target.shapeId && !item.after.cellId);
    const box = found?.after;
    const reason = !box?.measured ? 'unmeasured' : maxLines !== undefined && box.lineCount > maxLines ? 'line-count'
      : maxHeight !== undefined && box.requiredHeight > maxHeight ? 'height' : minScale !== undefined && box.scale < minScale || maxScale !== undefined && box.scale > maxScale ? 'text-scale'
      : minFontSize && (!box.sizes.length || Math.min(...box.sizes) < minFontSize) ? 'font-size'
      : box.overflow.x || box.overflow.y || box.clippedRanges.length ? 'overflow' : undefined;
    if (reason) conflicts.push({ ...target, reason, measured: box, alternatives: ['shorten-text', 'continue-on-next-slide', 'change-layout'] });
  }
  return conflicts;
}
