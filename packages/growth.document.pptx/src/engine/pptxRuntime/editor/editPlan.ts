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
import { optionalField, itemAt, isList } from '@mokrew/contracts/field-values';
import { checkTemplateBounds } from './templateBounds.js';
import { checkConstraints, continuationPolicy, paragraphPages } from './pageContinuation.js';
import { stylePlan } from './stylePlan.js';
import { selectSlideByIdOrPage } from '../ast/agentView.js';
import { slideTemplate } from '../ast/inspection.js';

import type { PresentationDrawing, PresentationEdit, PresentationSnapshot } from '../presentationTypes.js';
import type { StyleOptions } from './stylePlan.js';
import type { PlanConstraints, ParagraphLayout, PageLayout } from './pageContinuation.js';

type Deck = PresentationSnapshot['presentation'];
type Binding = {
  shapeId?:string; slotIndex?:number; text?:string; imageResourceId?:string;
  replacementMode?:string; focalPoint?:PresentationEdit['focalPoint'];
};
export type EditPlanOptions = StyleOptions & {
  snapshot?:string; layoutPartPath?:string; pages?:readonly {bindings:readonly Binding[]}[];
  requiredShapeIds?:readonly string[]; constraints?:PlanConstraints;
  headerRows?:number; rowsPerPage?:number; maxHeight?:number; maxLines?:number;
};
export type PlanTarget = {slideId:string; shapeId:string; type:string; slotIndex?:number};
export type TrialResult = {
  structuralChanges?:readonly {kind:string; copiedFromNodeId?:string; nodeId?:string}[];
  quality?: {layout:PageLayout}; changed:boolean; affectedSlideIds?:readonly string[];
};
type Trial = (command: PresentationEdit, options?: { checkQuality: boolean }) => TrialResult;
const batch = (commands: PresentationEdit[]) => ({ kind: 'document.batch', commands });
const location = (slideId: string, shapeId: string) => ({ slideId, shapeId });
function single(nodes: readonly PresentationDrawing[], shapeId: string | undefined) {
  const found = nodes.filter(n => n.id === shapeId);
  if (found.length !== 1 || !found[0]) throw new Error('找不到唯一的模板对象 ' + shapeId);
  return found[0];
}

// The transaction allocates IDs, taking undo branches into account. The plan
// does not reserve them. All copies precede edits so every page starts with
// the same unmodified template, and preflight and commit allocate in order.
function duplicate(slideId: string, position: number, count: number, trial: Trial) {
  if (!Number.isSafeInteger(count) || count < 1 || count > 50) throw new RangeError('一次可规划 1–50 张新页面。');
  const commands: PresentationEdit[] = Array.from({ length: count }, (_, i) => ({ kind: 'presentation.duplicateSlide', slideId, position: position + i }));
  const preview = trial(batch(commands));
  const ids: string[] = (preview.structuralChanges ?? []).filter(c =>
    c.kind === 'insert' && c.copiedFromNodeId === 'pptx:slide:' + slideId).flatMap(c => c.nodeId ? [c.nodeId.slice('pptx:slide:'.length)] : []);
  if (ids.length !== count || new Set(ids).size !== count) throw new Error('无法唯一确定新页面身份。');
  return { commands, ids };
}

function fill(presentation: Deck, options: EditPlanOptions, trial: Trial) {
  const { slide, position } = selectSlideByIdOrPage(presentation, options);
  const pages = options.pages ?? [];
  if (!isList(options.pages) || !pages.length) throw new Error('请指定模板各页要替换的内容。');
  const template = slideTemplate(presentation, slide, options.layoutPartPath, options.masterPartPath);
  if (!template.current) throw new Error('源页与所选母版或版式不一致。');
  const { ids, commands } = duplicate(slide.id, position + 1, pages.length, trial);
  const targets: PlanTarget[] = [];
  const required = options.requiredShapeIds ?? [];
  if (options.requiredShapeIds !== undefined && !isList(options.requiredShapeIds) || required.some(id => typeof id !== 'string' || !id) || new Set(required).size !== required.length) {
    throw new Error('必填对象必须是唯一的对象 ID。');
  }
  for (const [index, page] of pages.entries()) {
    const bindings = page.bindings;
    if (!isList(page.bindings) || !page.bindings.length) throw new Error('每个新页面至少需要一个绑定。');
    const bound = new Set<string>();
    for (const input of bindings) {
      const slot = input.slotIndex === undefined ? undefined : template.slots.filter(x => x.index === input.slotIndex);
      if (slot && (slot.length !== 1 || slot[0]?.status !== 'bound' || !slot[0].shapeId ||
          input.shapeId !== undefined && input.shapeId !== slot[0].shapeId)) throw new Error('占位符缺失、冲突或绑定有误，请指定唯一对象。');
      const shapeId = slot?.[0]?.shapeId ?? input.shapeId;
      if (!shapeId) throw new Error('找不到唯一的模板对象 ' + shapeId);
      const shape = single([...slide.elements], shapeId);
      if (bound.has(shapeId)) throw new Error('同一模板对象不能绑定两次。');
      bound.add(shapeId);
      const target = location(itemAt(ids, index), shapeId);
      const runs = shape.textBody?.paragraphs?.[0]?.runs;
      if (typeof input.text === 'string' && input.imageResourceId === undefined) {
        if (shape.type !== 'shape' || shape.textBody?.paragraphs?.length !== 1 || runs?.length !== 1 || !runs[0] ||
          runs[0].math || ('field' in runs[0] && runs[0].field) || runs[0].fieldId || runs[0].fieldType || runs[0].hyperlink || /[\r\n]/u.test(input.text)) {
          throw new Error('该绑定可能覆盖富文本、链接或字段，请使用精确文字范围。');
        }
        if (input.text !== runs[0].text) commands.push({ kind: 'presentation.setShapeTextCharacters', ...target,
          replacements: [{ paragraphIndex: 0, runIndex: 0, expected: runs[0].text, text: input.text }] });
      } else if (typeof input.imageResourceId === 'string' && input.text === undefined && shape.type === 'image') {
        const replacementMode = input.replacementMode ?? 'fill';
        const focalPoint = input.focalPoint ?? options.constraints?.focalPoint;
        commands.push({ kind: 'presentation.replaceImage', ...target, imageResourceId: input.imageResourceId,
          replacementMode, ...(focalPoint !== undefined ? { focalPoint } : {}) });
      } else throw new Error('模板绑定需要匹配的文本或图像资源。');
      if (required.includes(shapeId) && typeof input.text === 'string' && !input.text.trim()) throw new Error('必填对象不能为空 ' + shapeId);
      targets.push({ ...target, ...optionalField('slotIndex', input.slotIndex), type: shape.type });
    }
    const missing = required.filter(id => !bound.has(id));
    if (missing.length) throw new Error('第 ' + (index + 1) + ' 页缺少必填对象 ' + missing.join(', '));
  }
  return { ids, targets, commands, sourceSlideId: slide.id, layoutPartPath: template.layoutPartPath, masterPartPath: template.masterPartPath };
}

function split(presentation: Deck, options: EditPlanOptions, trial: Trial) {
  const { slide, position } = selectSlideByIdOrPage(presentation, options);
  const table = single([...slide.elements], options.shapeId);
  if (table.type !== 'table' || !table.rows) throw new Error('需要选择当前页的原生表格。');
  const { headerRows = 1, rowsPerPage = table.rows.length, maxHeight } = options;
  if (!Number.isSafeInteger(headerRows) || headerRows < 0 || !Number.isSafeInteger(rowsPerPage)
    || rowsPerPage <= headerRows || headerRows >= table.rows.length ||
    (maxHeight === undefined ? rowsPerPage >= table.rows.length : !Number.isSafeInteger(maxHeight) || maxHeight <= 0)) {
    throw new Error('请指定有效的表头行数和每页总行数或高度。');
  }
  const { policy, conflicts: blockers } = continuationPolicy(slide, table);
  if (blockers.length) return { policy, conflicts: blockers, commands: [] };
  const heights = [0];
  for (const row of table.rows) heights.push(itemAt(heights, heights.length - 1) + row.height);
  const height = (start: number, end: number) => itemAt(heights, headerRows) + itemAt(heights, end) - itemAt(heights, start);

  const spans: { start: number; end: number; cellId: string }[] = [];
  for (const row of table.rows) for (const cell of row.cells) {
    if (cell.rowSpan > 1 && !cell.verticalMerge && !cell.horizontalMerge) spans.push({ start: cell.row, end: cell.row + cell.rowSpan, cellId: cell.id });
  }
  const conflicts = (boundary: number) => spans.filter(s => s.start < boundary && s.end > boundary);
  if (conflicts(headerRows).length) return { conflicts: conflicts(headerRows), commands: [] };
  const pages: { start: number; end: number }[] = [];
  for (let start = headerRows; start < table.rows.length;) {
    let end = Math.min(table.rows.length, start + rowsPerPage - headerRows);
    while (end > start && (maxHeight !== undefined && height(start, end) > maxHeight || conflicts(end).length)) end--;
    if (end <= start) {
      const merged = spans.filter(span => span.start === start);
      return { policy, conflicts: merged.length ? merged : [{ reason: 'insufficient-height', row: start, minimumHeight: height(start, start + 1) }], commands: [] };
    }
    pages.push({ start, end });
    start = end;
  }
  if (pages.length < 2) return { policy, pages, commands: [] };
  if (pages.length * table.rows.length - table.rows.length > 1000) throw new Error('拆分需要的编辑命令过多，请减少续页。');
  const copies = duplicate(slide.id, position + 1, pages.length - 1, trial);
  const ids = [slide.id, ...copies.ids], commands = copies.commands;
  for (const [index, { start, end }] of pages.entries()) {
    for (let row = table.rows.length - 1; row >= headerRows; row--) {
      if (row >= start && row < end) continue;
      commands.push({ kind: 'presentation.deleteTableRow', ...location(itemAt(ids, index), table.id), ...optionalField('rowId', table.rows[row]?.id) });
    }
  }
  return { ids, pages: pages.map(p => ({ ...p, height: height(p.start, p.end) })), headerRows, commands, policy,
    sourceSlideId: slide.id, shapeId: table.id };
}

type Measure = (target: ReturnType<typeof location>) => ParagraphLayout | undefined;
function splitText(presentation: Deck, options: EditPlanOptions, trial: Trial, measure: Measure) {
  const { slide, position } = selectSlideByIdOrPage(presentation, options);
  const shape = single([...slide.elements], options.shapeId);
  const result = paragraphPages(slide, shape, options, measure(location(slide.id, shape.id)));
  if (!('pages' in result) || !result.pages || result.pages.length < 2) return { ...result, commands: [] };
  const copies = duplicate(slide.id, position + 1, result.pages.length - 1, trial);
  const ids = [slide.id, ...copies.ids], commands = copies.commands;
  const targets = ids.map(slideId => ({ ...location(slideId, shape.id), type: 'shape' }));
  for (const [i, { start, end, number }] of result.pages.entries()) {
    commands.push({ kind: 'presentation.setShapeText', ...location(itemAt(ids, i), shape.id),
      paragraphSlice: { start, end, expectedCount: result.expectedCount, ...(start && number ? { number } : {}) } });
  }
  return { ...result, ids, targets, sourceSlideId: slide.id, shapeId: shape.id, commands };
}

export function editPlan(presentation: Deck, options: EditPlanOptions, trial: Trial, measure: Measure) {
  if (!options.snapshot) throw new Error('编辑方案需要当前快照 snapshot。');
  const { action } = options;
  const plan = action === 'fill-template' ? fill(presentation, options, trial)
    : action === 'split-text' ? splitText(presentation, options, trial, measure)
    : action === 'split-table' ? split(presentation, options, trial)
      : action === 'title-styles' || action === 'role-styles' ? stylePlan(presentation, options) : undefined;
  if (!plan) throw new Error('未知的 PPTX 编辑方案。');
  const { commands, ...detail } = plan;
  if (!commands.length) return { scope: 'plan', action, ...detail, wouldChange: false };
  if (action === 'fill-template' && options.constraints && 'targets' in plan && plan.targets && plan.sourceSlideId) {
    const conflicts = checkTemplateBounds(presentation, options.constraints, {sourceSlideId: plan.sourceSlideId, targets:plan.targets});
    if (conflicts.length) return { scope:'plan', action, ...detail, conflicts, wouldChange:false };
  }
  const command = batch(commands);
  const result = trial(command, { checkQuality: true });
  if (action === 'fill-template' && options.constraints || action === 'split-text') {
    if (!('targets' in plan) || !plan.targets || !result.quality) throw new Error('缺少编辑方案的排版结果。');
    const limits = action === 'split-text' && 'maxHeight' in plan ? { maxHeight: plan.maxHeight, maxLines: plan.maxLines } : options.constraints;
    const conflicts = checkConstraints(plan.targets, limits ?? {}, result.quality.layout);
    if (conflicts.length) return { scope: 'plan', action, ...detail, conflicts, quality: result.quality, wouldChange: false };
  }
  return { scope: 'plan', action, ...detail, ...(options.constraints ? { constraints:options.constraints } : {}), command, wouldChange: result.changed, affectedSlideIds: result.affectedSlideIds,
    quality: result.quality, requiresConfirmation: true };
}
