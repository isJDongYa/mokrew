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
import { optionalField, isList } from '@mokrew/contracts/field-values';
import type { PptxDeliveryFormat } from '../ast/deliveryFormat.js';
import { selectSlideByIdOrPage } from '../ast/agentView.js';
import { inspectPptxQuality, qualityCodes } from '../ast/quality.js';
import { pptxPageRectangle } from '../ast/region.js';
import { difference, overlaps } from './pageInspection.js';
import { renderPage } from './pageRaster.js';
import type { createPptxPageCache } from './pageCache.js';
import type { Source } from './pageRaster.js';
import type { RenderOptions } from './pageRaster.js';
import type { PresentationSlide, PresentationDrawing } from '../presentationTypes.js';

export type DeliveryIssue = {
  code:string; severity:string; reason?:string; slideId?:string; page?:number; shapeId?:string; cellId?:string; inherited?:boolean;
  outsidePixels?:number; lineCount?:number; overflow?:{x:number;y:number}; clippedRanges?:readonly {start:number;end:number}[];
};
type VisualChange = ReturnType<typeof difference> & {page:number; slideId:string; resized:boolean; width:number; height:number;
  resourceCount:number; truncated:boolean};
type ExternalDependency = DeliveryIssue & {type:string;checked:boolean};


export const deliveryCodes = [...qualityCodes, 'font-fallback', 'text-overflow', 'render-limitation', 'external-dependency',
  'unmeasured', 'unavailable-image', 'accessibility', 'unsupported-font', 'visual-change', 'text-obscured', 'package-format'] as const;

// This report is a local projection. External declarations are never followed
// and glyph presence cannot be certified from a successful font lookup alone.
export function deliveryReport(source: Source, saved: Source, options: RenderOptions, signal?: AbortSignal, format?: PptxDeliveryFormat,
  cache?: ReturnType<typeof createPptxPageCache>) {
  const { ast } = source;
  const { offset = 0, limit = 24, issueKind, page, slideId } = options;
  if (![offset, limit].every(Number.isSafeInteger) || offset < 0 || limit < 1 || limit > 100) throw new RangeError('交付报告分页无效。');
  if (issueKind !== undefined && !deliveryCodes.some(code=>code===issueKind)) throw new Error('未知的交付检查类型。');
  const selected = page === undefined && slideId === undefined ? undefined : selectSlideByIdOrPage(ast.presentation, options).position;
  const visual = options.compareSaved === true;
  const expectedChanges = options.expectedChanges ?? [];
  if (options.expectedChanges !== undefined && (!visual || !isList(options.expectedChanges) || options.expectedChanges.length > 32)) {
    throw new Error('请启用保存版本对比，并按页提供至多 32 个预期区域。');
  }
  const allowed = new Map<string, ReturnType<typeof pptxPageRectangle>>();
  for (const change of expectedChanges) {
    if (!change || typeof change.slideId !== 'string' || allowed.has(change.slideId)) throw new Error('请按唯一幻灯片 ID 指定预期区域。');
    const target = selectSlideByIdOrPage(ast.presentation, { slideId: change.slideId });
    if (selected !== undefined && target.position !== selected) throw new Error('预期区域不在指定的页面上。');
    allowed.set(change.slideId, pptxPageRectangle(ast.presentation.slideSize, change.region));
  }
  const baseline = new Map<string, PresentationSlide>();
  const visualChanges: VisualChange[] = [];
  if (visual) for (const slide of saved.ast.presentation.slides) {
    if (baseline.has(slide.id)) throw new Error('保存版本中幻灯片 ID 重复。');
    baseline.set(slide.id, slide);
  }
  const totals: Record<string, number> = {};
  const items: DeliveryIssue[] = [];
  let total = 0, errors = 0, measured = 0, unmeasured = 0;
  function add(issue: DeliveryIssue) {
    totals[issue.code] = (totals[issue.code] ?? 0) + 1;
    if (issue.severity === 'error') errors++;
    if (issueKind !== undefined && issueKind !== issue.code) return;
    if (total++ >= offset && items.length < limit) items.push(issue);
  }
  signal?.throwIfAborted();
  for (const issue of format?.diagnostics ?? []) {
    if (selected === undefined || issue.page === undefined || issue.page === selected + 1) add(issue);
  }
  if (format?.summary.omittedDiagnostics) add({ code: 'incomplete', severity: 'error', reason: 'package-format-limit' });
  const geometry = inspectPptxQuality(ast.presentation, ast.resourcePaths, selected, 0, 10000);
  for (const item of geometry.issues.items) add(item);
  if (geometry.issues.nextOffset) add({ code: 'incomplete', reason: 'geometry-limit', severity: 'warning' });
  const external: ExternalDependency[] = [];
  for (const [index, slide] of ast.presentation.slides.entries()) {
    if (selected !== undefined && selected !== index) continue;
    signal?.throwIfAborted();
    const address = { page: index + 1, slideId: slide.id };
    const previous = baseline.get(slide.id);
    baseline.delete(slide.id);
    function dependencies(shapes: readonly PresentationDrawing[]) {
      for (const shape of shapes) {
        const target = { ...address, shapeId: shape.id };
        if (shape.externalSource || shape.sourceWorkbook?.kind === 'external' || shape.clickAction?.kind === 'external') {
          const item = { ...target, type: shape.type, code: 'external-dependency', severity: 'warning', checked: false };
          add(item);
          if (external.length < 100) external.push(item);
        }
        if (['image', 'chart', 'video'].includes(shape.type) && !shape.decorative && !shape.description && !shape.altText) {
          add({ ...target, code: 'accessibility', severity: 'info', reason: 'missing-description' });
        }
        if (shape.children) dependencies(shape.children);
      }
    }
    dependencies(slide.elements);
    if (measured + unmeasured >= 32) {
      unmeasured++;
      add({ ...address, severity: 'warning', code: 'unmeasured', reason: 'select-page' });
      continue;
    }
    try {
      const previousReport = visual ? undefined : cache?.delivery(source,index,signal);
      if (previousReport?.issues) {
        for (const issue of previousReport.issues) add(issue);
        measured++;
        continue;
      }
      const raster = renderPage(source, slide, { width: 640 }, signal);
      const { boxes, metadata } = raster;
      if (visual) {
        if (!previous) add({ ...address, code: 'visual-change', reason: 'slide-added', severity: 'warning' });
        else {
          const before = renderPage(saved, previous, { width: metadata.width, height: metadata.height }, signal);
          const diff = difference(raster, before, allowed.get(slide.id), false);
          const resized = before.metadata.size.width !== metadata.size.width || before.metadata.size.height !== metadata.size.height;
          if (resized || diff.changedPixels || diff.fontChange || diff.themeChange || diff.resourceChanges.length) {
            const { regions, resourceChanges, ...details } = diff;
            visualChanges.push({ ...address, ...details, resized, width: metadata.width, height: metadata.height,
              resourceCount: resourceChanges.length, resourceChanges: resourceChanges.slice(0, 16), regions: regions.slice(0, 8),
              truncated: diff.totalRegions > 8 || resourceChanges.length > 16 });
            if (resized || diff.outsidePixels) add({ ...address, code: 'visual-change', severity: 'warning',
              reason: resized ? 'slide-resized' : 'unexpected-pixels', outsidePixels: diff.outsidePixels });
          }
        }
      }
      const issues:DeliveryIssue[] = [];
      function observed(issue: DeliveryIssue) {
        add(issue);
        if (previousReport && issues.length<=1024) issues.push(issue);
      }
      const coverage = overlaps(raster);
      for (const candidate of coverage.candidates) {
        if (candidate.reason === 'text-on-text' || candidate.reason === 'opaque-frame' && candidate.full) {
          observed({ ...address, code: 'text-obscured', severity: 'warning', ...candidate });
        }
      }
      if (coverage.truncated) observed({ ...address, code: 'incomplete', reason: 'overlap-limit', severity: 'warning' });
      measured++;
      for (const line of boxes) {
        const target = { ...address, shapeId: line.shapeId, ...optionalField('cellId', line.cellId), inherited: line.inherited };
        if (!line.measured) observed({ ...target, code: 'unsupported-font', severity: 'warning' });
        if (line.overflow.x || line.overflow.y || line.clippedRanges.length) {
          observed({ ...target, code: 'text-overflow', severity: line.clippedRanges.length ? 'error' : 'warning',
            overflow: line.overflow, lineCount: line.lineCount, clippedRanges: line.clippedRanges });
        }
        for (const font of line.fonts) if (font.fallback) observed({ ...target, code: 'font-fallback', severity: 'warning', ...font });
      }
      const diagnosed = new Set<string>();
      for (const failure of metadata.failures) {
        diagnosed.add(failure.reason + ':' + (failure.resourceId ?? failure.shapeId ?? 'background'));
        observed({ ...address, ...failure, code: failure.reason.includes('image') ? 'unavailable-image' : 'render-limitation', severity: 'error' });
      }
      for (const reason of metadata.limitations) if (!diagnosed.has(reason)) {
        observed({ ...address, code: 'render-limitation', reason, severity: 'warning' });
      }
      previousReport?.remember?.(issues,metadata);
    } catch {
      signal?.throwIfAborted();
      unmeasured++;
      add({ ...address, code: 'unmeasured', severity: 'warning', reason: 'render-failed' });
    }
  }
  if (visual && selected === undefined) for (const slideId of baseline.keys()) {
    add({ slideId, code: 'visual-change', reason: 'slide-removed', severity: 'warning' });
  }
  return { scope: 'delivery', ...(visual ? { baselineSnapshot: saved.snapshot, visualChanges } : {}), status: errors ? 'blocked' : 'review-required', errors, totals, measured, unmeasured, external,
    format: format?.summary ?? { verdict: 'not-validated' },
    geometryComplete: geometry.complete && !geometry.issues.nextOffset, units: 'EMU',
    unchecked: ['glyph-coverage', 'external-file-availability', 'playback', 'office-roundtrip', ...(format?.summary.scope === 'package' ? [] : ['package-schema'])],
    issues: { total, offset, items, ...(offset + items.length < total ? { nextOffset: offset + items.length } : {}) } };
}
