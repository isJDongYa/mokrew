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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { childDrawingFrame, convertDrawingPoint, pageFrame, pointInParent } from '@mokrew/pptx-shared/drawing-frame';
import type { DrawingFrame, DrawingBounds, DrawingPoint as Point } from '@mokrew/pptx-shared/drawing-frame';
import { area, clip, clipToRectangle, corners, envelope, lineIntersects } from './frameGeometry.js';
import type { PptxDrawingAction } from './drawingAction.js';

type Size = { width: number; height: number };
type Shape = {
  readonly hidden?: boolean;
  readonly opacity?: number;
  readonly decorative?: boolean;
  readonly rotation?: number;
  readonly flipHorizontal?: boolean;
  readonly flipVertical?: boolean;
  readonly resourceId?: string;
  readonly id: string;
  readonly type: string;
  readonly name?: string;
  readonly text?: string;
  readonly bounds?: DrawingBounds;
  readonly childBounds?: DrawingBounds;
  readonly pictureSources?: Partial<Record<'embedded' | 'vector' | 'original' | 'link' | 'vectorLink', { missingPart?: string; relationshipId?: string }>>;
  readonly children?: readonly Shape[];
  readonly geometry?: { readonly preset?: string };
  readonly clickAction?: PptxDrawingAction;
  readonly hoverAction?: PptxDrawingAction;
};
type Page = {
  readonly id: string;
  readonly partPath?: string;
  readonly hidden?: boolean;
  readonly comments?: { readonly length: number };
  readonly modernComments?: { readonly length: number };
  readonly elements: readonly Shape[];
};
type Subject = { page: number; slideId: string; shapeId?: string; nodeId: string; groupPath?: readonly string[]; name?: string };
type Issue = Subject & {
  code: 'hidden-slide' | 'comments' | 'broken-link' | 'missing-resource' | 'unsupported' | 'invalid-frame'
    | 'outside' | 'bleed' | 'overflow' | 'incomplete' | 'text-overlap';
  severity: 'info' | 'warning' | 'error';
  count?: number;
  trigger?: 'click' | 'hover';
  targetSlideId?: string;
  resourceId?: string;
  relationshipId?: string;
  role?: keyof NonNullable<Shape['pictureSources']>;
  bounds?: DrawingBounds;
  excess?: { left: number; right: number; top: number; bottom: number };
  visibleRatio?: number;
  reason?: 'pair-limit';
  otherShapeId?: string;
  otherNodeId?: string;
  ratio?: number;
  lowerFraction?: number;
  upperFraction?: number;
  basis?: 'visible-text-frames';
};
type Frame = { subject: Subject; polygon: Point[]; area: number; box: DrawingBounds; layer: number };

export const qualityCodes = ['hidden-slide', 'comments', 'invalid-frame', 'outside', 'overflow', 'bleed',
  'text-overlap', 'missing-resource', 'broken-link', 'unsupported', 'incomplete'] as const;

export function inspectPptxQuality(presentation: { slides: readonly Page[]; slideSize: Size }, paths: readonly string[],
  selected: number | undefined, offset: number, limit: number, filter?: unknown) {
  if (filter !== undefined && !qualityCodes.some(code => code === filter)) throw new TypeError('未知的页面检查类型。');
  const size = presentation.slideSize;
  const viewport = corners(size);
  // A single-page scan needs the full roster only for internal links.
  let pageIds:Set<string> | undefined, pageParts:Set<string | undefined> | undefined, resources:Set<string> | undefined;
  const totals: Record<string, number> = {};
  const items: Issue[] = [];
  let total = 0, pages = 0, drawings = 0, testedPairs = 0, skippedHidden = 0, complete = true;
  function add(issue: Issue) {
    totals[issue.code] = (totals[issue.code] ?? 0) + 1;
    if (filter !== undefined && filter !== issue.code) return;
    if (total >= offset && items.length < limit) items.push(issue);
    total++;
  }

  const end = selected === undefined ? presentation.slides.length : selected+1;
  for (let index=selected ?? 0; index<end; index++) {
    const page = presentation.slides[index];
    if (!page) continue;
    pages++;
    const location = { page: index + 1, slideId: page.id, nodeId: 'pptx:slide:' + page.id };
    if (page.hidden) add({ ...location, code: 'hidden-slide', severity: 'info' });
    const comments = (page.comments?.length ?? 0) + (page.modernComments?.length ?? 0);
    if (comments) add({ ...location, code: 'comments', severity: 'info', count: comments });
    const texts: Frame[] = [];
    let layer = 0;
    function visit(shapes: readonly Shape[], frame: DrawingFrame, parents: readonly string[]) {
      for (const shape of shapes) {
        if (shape.hidden === true || shape.opacity === 0) { skippedHidden++; continue }
        drawings++;
        layer++;
        const subject = { ...location, shapeId: shape.id, ...optionalField('name', shape.name?.slice(0, 120)),
          nodeId: 'pptx:shape:' + location.slideId + ':' + shape.id, groupPath: parents };
        if (shape.clickAction || shape.hoverAction) for (const [trigger, action] of [['click', shape.clickAction], ['hover', shape.hoverAction]] as const) {
          const broken = action?.kind === 'slide' && (action.targetSlideId
            ? !(pageIds ??= new Set(presentation.slides.map(p=>p.id))).has(action.targetSlideId)
            : !action.target || !(pageParts ??= new Set(presentation.slides.map(p=>p.partPath))).has(action.target));
          if (action?.kind === 'unresolved' || broken) {
            add({ ...subject, code: 'broken-link', severity: 'error', trigger, ...optionalField('targetSlideId', action.targetSlideId) });
          }
        }
        const pictures = shape.pictureSources;
        if (pictures) for (const role of ['embedded', 'vector', 'original', 'link', 'vectorLink'] as const) {
          const source = pictures[role];
          if (source?.missingPart) add({ ...subject, code: 'missing-resource', severity: 'error',
            resourceId: source.missingPart, ...optionalField('relationshipId', source.relationshipId), role });
        }
        if (typeof shape.resourceId === 'string' && !(resources ??= new Set(paths)).has(shape.resourceId)) {
          add({ ...subject, code: 'missing-resource', severity: 'error', resourceId: shape.resourceId });
        }
        if (['unsupported', 'unknown', 'opaque'].includes(shape.type)) add({ ...subject, code: 'unsupported', severity: 'warning' });
        const { bounds } = shape;
        const line = shape.type === 'connector' || shape.type === 'line' || shape.geometry?.preset === 'line';
        if (!bounds || ![bounds.x, bounds.y, bounds.width, bounds.height, shape.rotation ?? 0].every(Number.isFinite)
            || bounds.width < 0 || bounds.height < 0 || !(bounds.width || bounds.height)
            || !line && (!bounds.width || !bounds.height)) {
          add({ ...subject, code: 'invalid-frame', severity: 'warning' });
          continue;
        }
        const transform = { bounds, rotation: Number(shape.rotation ?? 0), flipHorizontal: shape.flipHorizontal === true,
          flipVertical: shape.flipVertical === true };
        if (shape.children?.length) {
          const child = childDrawingFrame(frame, shape.id, transform, shape.childBounds);
          if (child.toPage) visit(shape.children, child, [...parents, shape.id]);
          else add({ ...subject, code: 'invalid-frame', severity: 'warning' });
          continue;
        }
        // With an untranslated page frame and no rotation or flip the
        // four affine evaluations reduce to a translation. Stay in the
        // range where the original half-extent arithmetic is exact.
        const { x, y, width, height } = bounds;
        const aligned = frame === pageFrame && !transform.rotation && !transform.flipHorizontal && !transform.flipVertical &&
          Number.isSafeInteger(x) && Number.isSafeInteger(y) && Number.isSafeInteger(width) && Number.isSafeInteger(height) &&
          Math.abs(x) + width < 2 ** 51 && Math.abs(y) + height < 2 ** 51 && !Object.is(x,-0) && !Object.is(y,-0);
        // A top-level, integral box wholly inside the slide cannot add
        // an overflow issue. Non-text objects have no remaining pair work.
        // Preserve the original polygon area calculation for text frames.
        const contained = aligned && x >= 0 && y >= 0 && x + width <= size.width && y + height <= size.height;
        if (contained && (shape.decorative === true || !shape.text?.trim())) continue;
        const points = aligned
          ? [{x,y},{x:x+width,y},{x:x+width,y:y+height},{x,y:y+height}]
          : corners(bounds).map(p => convertDrawingPoint(pointInParent(transform, p), frame, pageFrame))
              .filter((p): p is Point => !!p);
        if (points.length !== 4) { add({ ...subject, code: 'invalid-frame', severity: 'warning' }); continue }
        if (contained) {
          const visibleArea = Math.abs(area(points));
          if (visibleArea >= 1) texts.push({ subject, layer, box: bounds, polygon: points, area: visibleArea });
          continue;
        }
        const box = envelope(points);
        const excess = { left: Math.max(0, Math.round(-box.x)), top: Math.max(0, Math.round(-box.y)),
          right: Math.max(0, Math.round(box.x + box.width - size.width)), bottom: Math.max(0, Math.round(box.y + box.height - size.height)) };
        const visible = clipToRectangle(points, viewport);
        const visibleArea = Math.abs(area(visible));
        if (excess.left || excess.top || excess.right || excess.bottom) {
          const fullArea = visible===points ? visibleArea : Math.abs(area(points));
          const outside = fullArea < 1 ? !lineIntersects(itemAt(points, 0), itemAt(points, 2), size) : visibleArea < 1;
          const bleed = !outside && !shape.text?.trim() && (shape.decorative === true ||
            box.x <= 0 && box.y <= 0 && box.width + box.x >= size.width && box.height + box.y >= size.height);
          add({ ...subject, code: outside ? 'outside' : bleed ? 'bleed' : 'overflow',
            severity: outside ? 'error' : bleed ? 'info' : 'warning', bounds: box, excess,
            ...optionalField('visibleRatio', fullArea >= 1 ? Math.min(1, visibleArea / fullArea) : undefined) });
        }
        if (shape.text?.trim() && shape.decorative !== true && visibleArea >= 1) {
          texts.push({ subject, layer, box: visible===points ? box : envelope(visible), polygon: visible, area: visibleArea });
        }
      }
    }
    visit(page.elements, pageFrame, []);
    texts.sort((a, b) => a.box.x - b.box.x || a.layer - b.layer);
    // Keep worst-case work bounded even for thousands of coincident labels.
    if (!complete) continue;
    pairs: for (let i = 0; i < texts.length; i++) {
      const first = itemAt(texts, i);
      for (let j = i + 1; j < texts.length; j++) {
        const second = itemAt(texts, j);
        if (second.box.x >= first.box.x + first.box.width) break;
        if (testedPairs >= 100_000) {
          complete = false;
          add({ ...location, code: 'incomplete', severity: 'warning', reason: 'pair-limit' });
          break pairs;
        }
        testedPairs++;
        if (second.box.y >= first.box.y + first.box.height || first.box.y >= second.box.y + second.box.height) continue;
        const intersection = Math.abs(area(clip(first.polygon, second.polygon)));
        const ratio = Math.min(1, intersection / Math.min(first.area, second.area));
        if (intersection < 1 || ratio < 0.05) continue;
        const [lower, upper] = first.layer < second.layer ? [first, second] : [second, first];
        add({ ...lower.subject, code: 'text-overlap', severity: 'warning', ...optionalField('otherShapeId', upper.subject.shapeId),
          otherNodeId: upper.subject.nodeId, ratio, lowerFraction: Math.min(1, intersection / lower.area),
          upperFraction: Math.min(1, intersection / upper.area), basis: 'visible-text-frames' });
      }
    }
  }
  return { pages, drawings, skippedHidden, testedPairs, complete, totals, units: 'EMU', textFrameOverlapThreshold: 0.05,
    unchecked: ['glyph-coverage', 'text-overflow', 'pixel-occlusion', 'external-file-availability', 'inherited-drawings'],
    issues: { total, offset, items, ...(offset + items.length < total ? { nextOffset: offset + items.length } : {}) } };
}

type QualitySnapshot = {
  readonly presentation: Parameters<typeof inspectPptxQuality>[0];
  readonly resourcePaths: readonly string[];
};

// Compare both complete decks. A slide deletion may break links on pages
// whose own AST was not touched. Never infer a fix from a truncated scan.
export function comparePptxQuality(before: QualitySnapshot, after: QualitySnapshot, signal?: AbortSignal) {
  const scan = (snapshot: QualitySnapshot) => {
    signal?.throwIfAborted();
    const report = inspectPptxQuality(snapshot.presentation, snapshot.resourcePaths, undefined, 0, 4096);
    const { issues, complete, totals } = report;
    return { issues, summary: { complete, total: issues.total, totals }, unchecked: report.unchecked };
  };
  const first = scan(before), last = before === after ? first : scan(after);
  signal?.throwIfAborted();
  const summary = { before: first.summary, after: last.summary, unchecked: last.unchecked, units: 'EMU' };
  if (!first.summary.complete || !last.summary.complete || first.issues.nextOffset || last.issues.nextOffset) {
    return { ...summary, complete: false, reason: first.issues.nextOffset || last.issues.nextOffset ? 'issue-limit' : 'pair-limit' };
  }
  // Match stable node identities across page moves. User text, asset data
  // and shape names do not belong in the command receipt.
  const key = (issue: Issue) => JSON.stringify([issue.code, issue.nodeId, issue.otherNodeId, issue.trigger]);
  function evidence(issue: Issue) {
    const { nodeId, slideId, shapeId, code, severity, otherNodeId, trigger, bounds, excess, visibleRatio,
      ratio, lowerFraction, upperFraction, count, targetSlideId } = issue;
    return { nodeId, slideId, shapeId, code, severity, otherNodeId, trigger, bounds, excess, visibleRatio,
      ratio, lowerFraction, upperFraction, count, targetSlideId };
  }
  const remaining = new Map(first.issues.items.map(issue => [key(issue), evidence(issue)]));
  const introduced: ReturnType<typeof evidence>[] = [], changed: {before: ReturnType<typeof evidence>; after: ReturnType<typeof evidence>}[] = [];
  for (const issue of last.issues.items) {
    const id = key(issue), previous = remaining.get(id), current = evidence(issue);
    remaining.delete(id);
    if (!previous) introduced.push(current);
    else if (JSON.stringify(previous) !== JSON.stringify(current)) changed.push({ before: previous, after: current });
  }
  const take = <T>(items: T[]) => ({ total: items.length, items: items.slice(0, 50), truncated: items.length > 50 });
  return { ...summary, complete: true, resolved: take([...remaining.values()]), introduced: take(introduced), changed: take(changed) };
}
