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
import { optionalField } from '@mokrew/contracts/field-values';
import type { PresentationSlide } from '../presentationTypes.js';
import { chartHit, chartSize } from '@mokrew/document/drawing/slide-chart-scene';
import { childDrawingFrame, convertDrawingPoint, pageFrame, pointInParent, shapeDrawingFrame } from '@mokrew/pptx-shared/drawing-frame';
import { localToPage } from './textLayout.js';
import { readPptxAgentView, selectSlideByIdOrPage } from '../ast/agentView.js';
import { area, clip, corners } from '../ast/frameGeometry.js';
import { pptxPageRectangle } from '../ast/region.js';
import { finishSteps } from '../workSteps.js';
import { hash, renderPage, renderPageSteps } from './pageRaster.js';
import type { Raster, Source, TextBox, RenderOptions } from './pageRaster.js';
import { ranges } from './textLayout.js';
import type { Frame } from './textLayout.js';

function reference(...args: Parameters<typeof referenceSteps>) {
  return finishSteps(referenceSteps(...args));
}

function* referenceSteps(saved: Source, id: string, options: RenderOptions, signal?: AbortSignal) {
  const slides = saved.ast.presentation.slides.filter(s => s.id === id);
  if (slides.length !== 1 || !slides[0]) return;
  return yield* renderPageSteps(saved, slides[0], options, signal);
}

// Compare actual pixels before marking the image. The optional expected area
// never suppresses changes, even when a tile crosses the boundary.
export function difference(now: Raster, before: Raster, expected?: Frame, annotate = true) {
  const { width, height } = now.metadata;
  const current = now.ctx.getImageData(0, 0, width, height);
  const previous = before.ctx.getImageData(0, 0, width, height).data;
  const next = current.data;
  let changedPixels = 0, outsidePixels = 0;
  const tiles = new Map<number, { x: number; y: number; right: number; bottom: number; outside: boolean }>();
  const stride = Math.ceil(width / 32);
  for (let i = 0; i < next.length; i += 4) {
    if (next[i] === previous[i] && next[i + 1] === previous[i + 1] && next[i + 2] === previous[i + 2] && next[i + 3] === previous[i + 3]) continue;
    const x = i / 4 % width, y = Math.floor(i / 4 / width);
    const px = (x + 0.5) / now.page.sx, py = (y + 0.5) / now.page.sy;
    const outside = !expected || px < expected.x || px >= expected.x + expected.width || py < expected.y || py >= expected.y + expected.height;
    changedPixels++;
    if (outside) outsidePixels++;
    const key = Math.floor(y / 32) * stride + Math.floor(x / 32);
    const rect = tiles.get(key) ?? { x, y, right: x + 1, bottom: y + 1, outside };
    rect.x = Math.min(rect.x, x); rect.right = Math.max(rect.right, x + 1);
    rect.bottom = y + 1; rect.outside ||= outside;
    tiles.set(key, rect);
    next[i] = outside ? 223 : 20; next[i + 1] = outside ? 42 : 165; next[i + 2] = outside ? 74 : 122; next[i + 3] = 255;
  }
  if (annotate && changedPixels) now.ctx.putImageData(current, 0, 0);
  const resources = new Set([...Object.keys(before.metadata.resources), ...Object.keys(now.metadata.resources)]);
  return { changedPixels, outsidePixels, units: 'px', totalRegions: tiles.size, truncated: tiles.size > 256,
    regions: [...tiles.values()].slice(0, 256).map(({ x, y, right, bottom, outside }) => ({ x, y, width: right - x, height: bottom - y, outside })),
    fontChange: before.metadata.fontHash !== now.metadata.fontHash, themeChange: before.metadata.themeHash !== now.metadata.themeHash,
    resourceChanges: [...resources].filter(id => before.metadata.resources[id] !== now.metadata.resources[id]),
    baselineLimitations: before.metadata.limitations };
}

export function pageImage(...args: Parameters<typeof pageImageSteps>) {
  return finishSteps(pageImageSteps(...args));
}

export function* pageImageSteps(current: Source, saved: Source, options: RenderOptions, signal?: AbortSignal,
  dependencies?: { usesTableStyles: boolean }) {
  const { slide, position } = selectSlideByIdOrPage(current.ast.presentation, options);
  if (options.expectedRegion && options.compareSaved !== true) throw new Error('预期区域需要同时启用保存版本对比。');
  const expected = options.expectedRegion && pptxPageRectangle(current.ast.presentation.slideSize, options.expectedRegion);
  const now = yield* renderPageSteps(current, slide, options, signal);
  // The raster traversal includes inherited, nested and diagram drawings.
  if (dependencies) dependencies.usesTableStyles = now.tables.length > 0;
  let comparison: ({ snapshot: string } & ReturnType<typeof difference>) | undefined;
  if (options.compareSaved === true) {
    const before = yield* referenceSteps(saved, slide.id, { ...options, width: now.metadata.width, height: now.metadata.height }, signal);
    if (!before) throw new Error('保存版本中没有唯一对应的幻灯片。');
    comparison = { snapshot: saved.snapshot, ...difference(now, before, expected) };
  }
  // Even a short paint can precede a long, indivisible native PNG encode.
  // Deliver queued cancellation and close events before entering the encoder.
  yield 'dispatch' as const;
  const bytes = now.ctx.canvas.encodeSync('png');
  signal?.throwIfAborted();
  return { bytes, mimeType: 'image/png', metadata: { page: position + 1, ...now.metadata, sha256: hash(bytes), comparison } };
}

export function overlaps(raster: Raster) {
  const viewport = corners(raster.metadata.size);
  const candidates: {
    lower:string; lowerCell?:string; upper:string; reason:string; lowerGroupPath:string[]; upperGroupPath:string[];
    lowerLayer:number; upperLayer:number; role:string; opacity:number; frameRatio:number; textRatio:number;
    full:boolean; basis:string;
  }[] = [];
  let tested = 0;
  for (const lower of raster.boxes) {
    const visible = lower.glyphs.map(g => clip(g.visible, viewport)).filter(p => Math.abs(area(p)) > 1);
    const total = visible.reduce((n, p) => n + Math.abs(area(p)), 0);
    if (!total) continue;
    for (const upper of raster.surfaces) {
      if (upper.layer <= lower.layer) continue;
      if ((tested += visible.length) > 250_000 || candidates.length >= 200) return { candidates, truncated: true };
      const cover = visible.reduce((n, p) => n + Math.abs(area(clip(p, upper.polygon))), 0);
      if (cover < 1) continue;
      const lines = raster.boxes.filter(b => b.layer === upper.layer && !b.inherited).flatMap(b => b.lines);
      let shared = 0;
      for (const line of lines) {
        if ((tested += visible.length) > 250_000) return { candidates, truncated: true };
        shared += visible.reduce((n, p) => n + Math.abs(area(clip(p, line.polygon))), 0);
      }
      const reason = upper.role === 'decorative' ? 'decorative-overlay' : shared > 1 ? 'text-on-text' : !upper.opacity ? 'transparent' :
        upper.role === 'background' ? 'background' : upper.opacity < 1 ? 'translucent' : 'opaque-frame';
      candidates.push({ lower: lower.shapeId, ...optionalField('lowerCell', lower.cellId), upper: upper.shapeId, reason,
        lowerGroupPath: lower.groupPath, upperGroupPath: upper.groupPath,
        lowerLayer:lower.layer, upperLayer:upper.layer, role: upper.role, opacity: upper.opacity, frameRatio: Math.min(1, cover / total),
        textRatio: Math.min(1, shared / total), full: cover / total > 0.99999, basis: 'visible-character-boxes' });
    }
  }
  return { candidates, truncated: false };
}

const matches = (a: TextBox, b: Pick<TextBox,'shapeId'|'cellId'> | Pick<RenderOptions,'shapeId'|'cellId'>) => !a.inherited && (b.shapeId === undefined || b.shapeId === a.shapeId) &&
  (b.cellId === undefined || b.cellId === a.cellId);

// AutoFit grows a text frame in its own coordinate space. Keep the anchored
// baseline edge fixed in its parent, then check all four page-space corners.
function resizeProposal(box: TextBox, slide: PresentationSlide, page: Pick<Frame, 'width'|'height'>, afterEdit = false) {
  if (!box.measured || box.inherited || box.cellId || box.rotated || box.limitations.length ||
    box.fit!=='shape-autofit' || box.columns!==1 || box.expansion.axis !== 'y') return;
  if (afterEdit && (!box.fonts.length || box.fonts.some(face=>face.fallback || !face.digest))) return;
  let siblings = slide.elements, frame = pageFrame;
  for (const id of box.groupPath) {
    const group = siblings?.find(node => node.id === id);
    if (!group?.bounds || !group.childBounds || group.locks?.noSelect) return;
    frame = childDrawingFrame(frame, id, group, group.childBounds);
    if (!frame.toPage) return;
    siblings = group.children ?? [];
  }
  const shape = siblings?.find(node => node.id === box.shapeId);
  if (!shape?.bounds || shape.geometry?.preset !== 'rect' || shape.locks?.noResize ||
    shape.locks?.noSelect || shape.locks?.noChangeAspect) return;
  const original = shape.bounds;
  const natural = afterEdit && shape.textBody?.properties?.wrap==='none';
  if (!natural && box.expansion.amount <= 0) return;
  const bounds = natural ? { ...original, width:box.requiredWidth, height:box.requiredHeight }
    : { ...original, height: original.height + box.expansion.amount };
  if (bounds.width<=0 || bounds.height<=0 || (bounds.width===original.width && bounds.height===original.height)) return;
  const factor = box.anchor === 'middle' ? 0.5 : box.anchor === 'bottom' ? 1 : 0;
  const align = shape.textBody?.paragraphs[0]?.alignment;
  const horizontal = !natural || align==='center' ? 0.5 : align==='right' ? 1 : 0;
  const before = pointInParent(shape, { x: original.width * horizontal, y: original.height * factor });
  const after = pointInParent({ ...shape, bounds }, { x: bounds.width * horizontal, y: bounds.height * factor });
  bounds.x = Math.round(original.x + before.x - after.x);
  bounds.y = Math.round(original.y + before.y - after.y);
  if (shape.locks?.noMove && (original.x !== bounds.x || original.y !== bounds.y)) return;
  const next = shapeDrawingFrame(frame, { ...shape, bounds });
  for (const corner of corners(bounds)) {
    const point = convertDrawingPoint(corner, next, pageFrame);
    if (!point || point.x < 0 || point.x > page.width || point.y < 0 || point.y > page.height) return;
  }
  return { kind: 'presentation.setShapeTransform', slideId: slide.id, shapeId: box.shapeId, bounds };
}

// The caller measures the candidate AST. Merely opening the presentation or
// moving the caret cannot produce a persistent transform.
export function measurePageText(source: Source, slide: PresentationSlide, signal?: AbortSignal) {
  return renderPage(source, slide, {width:640}, signal).boxes;
}

export function candidateTextFit(source:Source, target:{slideId:string;shapeId:string}, signal?:AbortSignal, options?:RenderOptions) {
  const {slide}=selectSlideByIdOrPage(source.ast.presentation,{slideId:target.slideId});
  const raster=renderPage(source,slide,{width:640,...options},signal);
  const matching=raster.boxes.filter(box=>!box.inherited && !box.cellId && box.shapeId===target.shapeId);
  const box=matching[0];
  if (matching.length!==1 || !box || !options && box.fit!=='shape-autofit') return;
  // Recipient measurements describe a projection. Only the document's own
  // layout may propose a geometry change for explicit author confirmation.
  const resize=options ? undefined : resizeProposal(box,slide,raster.page,true);
  let scope=slide.elements;
  for (const id of box.groupPath) scope=scope.find(s=>s.id===id)?.children??[];
  const original=scope.find(s=>s.id===box.shapeId)?.bounds;
  return {original,resize,groupPath:box.groupPath,anchor:box.anchor,
    ...(options && {scale:box.scale,lineSpaceReduction:box.lineSpaceReduction,fitMethod:box.fitMethod,
      limitations:box.limitations,attempts:box.fitAttempts,uncontained:box.uncontainedRanges}),
    fontIds:box.fonts.map(f=>f.digest),temporary:box.fonts.some(f=>f.fallback || !f.digest),
    lineCount:box.lineCount,overflow:box.overflow,clipped:box.clippedRanges,
    lines:box.lines.slice(0,256).map(({start,end,bounds,baseline})=>({start,end,bounds,baseline}))};
}

function summarize(box: TextBox, slide: PresentationSlide, page: Pick<Frame, 'width'|'height'>, before?: Raster) {
  const { glyphs: _glyphs, lines, ...item } = box;
  const previous = before?.boxes.find(b => matches(b, box) && b.cellId === box.cellId);
  const change = previous && { lineDelta: box.lineCount - previous.lineCount, previousOverflow: previous.overflow,
    previousScale: previous.scale, previousFonts: previous.fonts, previousClippedRanges: previous.clippedRanges };
  const resize = resizeProposal(box, slide, page);
  return { ...item, lines: lines.slice(0, 256), truncated: lines.length > 256, change, resize };
}

export function inspectPage(current: Source, saved: Source, options: RenderOptions, fallbackPage?: number, signal?: AbortSignal) {
  const { scope, offset = 0, limit = 24 } = options;
  if (![offset, limit].every(Number.isSafeInteger) || offset < 0 || limit < 1 || limit > 100) throw new RangeError('排版查询分页无效。');
  if (!['fixed', 'grow', 'manual'].includes(options.tablePolicy ?? 'fixed')) throw new Error('未知的表格行高策略。');
  const { slide, position } = selectSlideByIdOrPage(current.ast.presentation, options, fallbackPage);
  if (scope === 'region') {
    const result = readPptxAgentView(current.ast, options, fallbackPage).pptx;
    if (!('hits' in result)) throw new Error('Missing PPTX region selection');
    const raster = renderPage(current, slide, { width: 1280, ...optionalField('fitProfile', options.fitProfile), ...optionalField('omitMasterDecoration', options.omitMasterDecoration) }, signal);
    const items = result.hits.items.map(hit => {
      if (hit.type === 'chart') {
        const chart = raster.charts.find(c=>!c.inherited && c.shapeId===hit.shapeId &&
          JSON.stringify(c.groupPath)===JSON.stringify(hit.groupPath));
        if (!chart) return { ...hit, limitations:['chart-unmeasured'] };
        const rect = result.region;
        const center = convertDrawingPoint({ x:rect.x+rect.width/2, y:rect.y+rect.height/2 },pageFrame,chart.frame);
        if (!center) return hit;
        const scaleX = chart.width/chartSize.width, scaleY = chart.height/chartSize.height;
        const item = chartHit(chart.scene,{x:center.x/scaleX,y:center.y/scaleY},{x:1,y:1});
        if (!item) return hit;
        const { target, box } = item;
        const polygon = localToPage(chart.frame)({x:box.x*scaleX,y:box.y*scaleY,width:box.width*scaleX,height:box.height*scaleY});
        const plots = chart.shape.plots?.length ? chart.shape.plots : [chart.shape];
        const locations = plots.flatMap((plot,plotIndex) => (plot.series ?? []).flatMap((series,index) =>
          target.seriesIndex !== undefined && (series.index ?? index) === target.seriesIndex ? [{plotIndex,seriesIndex:index}] : []));
        const selector = locations.length===1 ? {scope:'chart',slideId:slide.id,shapeId:hit.shapeId,...locations[0],
          ...(target.pointIndex !== undefined ? {pointIndex:target.pointIndex} : {}),snapshot:current.snapshot} : undefined;
        return { ...hit, chartElement:{ ...target, polygon, selector,
          ...(locations.length>1 ? {limitation:'ambiguous-series-index'} : {}) } };
      }
      const box = raster.boxes.find(b => matches(b, hit) && b.cellId === hit.cellId);
      if (!box || !box.measured || Math.abs(area(hit.intersection)) < 1) return hit;
      return { ...hit, textRanges: ranges(box.glyphs.filter(g => Math.abs(area(clip(g.visible, hit.intersection))) > 1)),
        limitations: box.limitations };
    });
    return { ...result, basis: 'drawing-frames+measured-character-boxes', hits: { ...result.hits, items },
      unchecked: ['glyph-outlines', 'pixel-occlusion', 'nonrectangular-masks', 'inherited-drawings'] };
  }
  const raster = renderPage(current, slide, options, signal);
  const before = options.compareSaved === true ? reference(saved, slide.id, options, signal) : undefined;
  const selected = raster.boxes.filter(b => matches(b, options));
  const tables = raster.tables.filter(t => !options.shapeId || t.shapeId === options.shapeId);
  if ((options.shapeId || options.cellId) && !selected.length && (!tables.length || options.cellId) &&
     !(options.detail && !options.cellId && raster.charts.some(c=>c.shapeId===options.shapeId))) throw new Error('指定对象没有可测量的文字或表格。');
  const {characterOffset = 0, characterLimit = 64} = options;
  if (!Number.isSafeInteger(characterOffset) || characterOffset < 0 ||
      !Number.isSafeInteger(characterLimit) || characterLimit < 1 || characterLimit > 256) {
    throw new RangeError('排版字符区域分页无效。');
  }
  if (characterOffset && !options.snapshot) throw new Error('字符分页需要原始快照。');
  const items = selected.slice(offset, offset + limit).map(box => {
    const summary = summarize(box, slide, raster.page, before);
    if (!options.shapeId || options.detail !== true || selected.length !== 1) return summary;
    const total=box.glyphs.length;
    return { ...summary, characters:{ total, offset:characterOffset,
      items:box.glyphs.slice(characterOffset, characterOffset+characterLimit),
      ...(characterOffset+characterLimit < total ? {nextOffset:characterOffset+characterLimit} : {}) } };
  });
  const charts = options.detail === true ? raster.charts.filter(c=>!c.inherited && (!options.shapeId || c.shapeId===options.shapeId))
    .slice(0,limit).map(c=>({shapeId:c.shapeId,groupPath:c.groupPath,total:c.scene.length,offset,
      ...(c.scene.length > offset+limit ? {nextOffset:offset+limit} : {}),
      items:c.scene.slice(offset,offset+limit).map(({target,box})=>({ ...target,
        polygon:localToPage(c.frame)({x:box.x*c.width/chartSize.width,y:box.y*c.height/chartSize.height,
          width:box.width*c.width/chartSize.width,height:box.height*c.height/chartSize.height}) })) })) : [];
  return { scope, page: position + 1, ...raster.metadata, units: 'EMU', fontUnits: 'pt',
    baseline: before ? saved.snapshot : undefined, boxes: { total: selected.length, items, offset,
      ...(offset + items.length < selected.length ? { nextOffset: offset + items.length } : {}) },
    ...(options.detail === true ? { drawings: { total:raster.description.drawings.length, offset,
      items:raster.description.drawings.slice(offset,offset+limit),
      ...(offset+limit < raster.description.drawings.length ? { nextOffset:offset+limit } : {}) },
      backgroundHash:raster.description.background } : {}),
    ...(charts.length ? {charts} : {}), tables, overlaps: overlaps(raster) };
}

function summary(box: TextBox) {
  return { shapeId: box.shapeId, cellId: box.cellId, scale: box.scale, lineCount: box.lineCount, requiredHeight: box.requiredHeight,
    overflow: box.overflow, clippedRanges: box.clippedRanges, measured: box.measured, limitations: box.limitations,
    sizes: [...new Set(box.fonts.map(f => f.size))] };
}

// Bounded candidate diagnostics. Never publish the candidate or return its text.
export function compareLayout(before: Source, after: Source, affected: string[], signal?: AbortSignal) {
  const changes: {slideId:string;before?:ReturnType<typeof summary>;after:ReturnType<typeof summary>;
    alternatives:string[];resize?:ReturnType<typeof resizeProposal>}[] = [], skipped: string[] = [];
  let tested = 0, total = 0;
  for (const id of new Set(affected)) {
    signal?.throwIfAborted();
    if (tested >= 8) { skipped.push(id); continue }
    try {
      const base = reference(before, id, { width: 640 }, signal);
      const next = reference(after, id, { width: 640 }, signal);
      if (!next) { skipped.push(id); continue }
      tested++;
      const previous = new Map(base?.boxes.filter(b => !b.inherited).map(b => [JSON.stringify([b.shapeId, b.cellId]), summary(b)]));
      for (const box of next.boxes) {
        if (box.inherited) continue;
        const old = previous.get(JSON.stringify([box.shapeId, box.cellId])), value = summary(box);
        if (JSON.stringify(old) === JSON.stringify(value)) continue;
        const overflow = !!(box.overflow.x || box.overflow.y || box.clippedRanges.length);
        const alternatives = !box.measured ? ['manual-review'] : !overflow ? [] :
          box.cellId ? ['adjust-row-heights', 'split-content'] : ['shorten-text', 'enlarge-frame', 'continue-on-next-slide'];
        total++;
        if (changes.length < 100) {
          const slide=after.ast.presentation.slides.find(page=>page.id===id);
          const resize=slide && resizeProposal(box,slide,next.page,true);
          changes.push({ slideId: id, ...optionalField('before', old), after: value, alternatives, ...(resize?{resize}:{}) });
        }
      }
    } catch {
      signal?.throwIfAborted();
      skipped.push(id);
    }
  }
  return { basis: 'local-character-boxes', units: 'EMU', tested, skipped, total, changes, truncated: changes.length < total };
}
