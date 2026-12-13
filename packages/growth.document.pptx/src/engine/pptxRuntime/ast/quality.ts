import { childDrawingFrame, convertDrawingPoint, pageFrame, pointInParent } from '@mokrew/document/drawing/drawing-frame';
import type { DrawingFrame, DrawingBounds, DrawingPoint as Point } from '@mokrew/document/drawing/drawing-frame';
import type { PptxDrawingAction } from './drawingAction.js';

type Size = { width: number; height: number };
type Shape = Readonly<Record<string, unknown>> & {
  readonly id: string;
  readonly type: string;
  readonly name?: string;
  readonly text?: string;
  readonly bounds?: DrawingBounds;
  readonly children?: readonly Shape[];
  readonly geometry?: { readonly preset?: string };
  readonly clickAction?: PptxDrawingAction;
  readonly hoverAction?: PptxDrawingAction;
};
type Page = {
  readonly id: string;
  readonly hidden?: boolean;
  readonly comments?: readonly unknown[];
  readonly modernComments?: readonly unknown[];
  readonly elements: readonly Shape[];
};
type Subject = { page: number; slideId: string; shapeId?: string; nodeId: string; groupPath?: readonly string[]; name?: string };
type Issue = Subject & { code: string; severity: 'info' | 'warning' | 'error'; [key: string]: unknown };
type Frame = { subject: Subject; polygon: Point[]; area: number; box: DrawingBounds; layer: number };

const cross = (a: Point, b: Point, p: Point) => (b.x - a.x) * (p.y - a.y) - (b.y - a.y) * (p.x - a.x);
const area = (polygon: readonly Point[]) => polygon.reduce((sum, p, i) => {
  const next = polygon[(i + 1) % polygon.length]!;
  return sum + p.x * next.y - p.y * next.x;
}, 0) / 2;

// Sutherland–Hodgman on convex transformed drawing frames. A flip changes
// winding. Clipping both frames to the page excludes off-slide intersections.
function clip(subject: Point[], mask: Point[]) {
  let result = subject;
  const winding = Math.sign(area(mask));
  for (let i = 0; i < mask.length && result.length; i++) {
    const a = mask[i]!, b = mask[(i + 1) % mask.length]!;
    const input = result;
    result = [];
    let previous = input.at(-1)!;
    let distance = winding * cross(a, b, previous);
    for (const point of input) {
      const next = winding * cross(a, b, point);
      if ((distance < 0) !== (next < 0)) {
        const t = distance / (distance - next);
        result.push({ x: previous.x + t * (point.x - previous.x), y: previous.y + t * (point.y - previous.y) });
      }
      if (next >= 0) result.push(point);
      previous = point;
      distance = next;
    }
  }
  return result;
}

const corners = ({ width, height }: Size) => [{ x: 0, y: 0 }, { x: width, y: 0 }, { x: width, y: height }, { x: 0, y: height }];
function envelope(points: Point[]): DrawingBounds {
  const xs = points.map(p => p.x), ys = points.map(p => p.y);
  const x = Math.min(...xs), y = Math.min(...ys);
  return { x, y, width: Math.max(...xs) - x, height: Math.max(...ys) - y };
}
function lineIntersects(a: Point, b: Point, size: Size) {
  let low = 0, high = 1;
  for (const [start, delta, limit] of [[a.x, b.x - a.x, size.width], [a.y, b.y - a.y, size.height]] as const) {
    if (!delta) { if (start < 0 || start > limit) return false; continue }
    const from = -start / delta, to = (limit - start) / delta;
    low = Math.max(low, Math.min(from, to));
    high = Math.min(high, Math.max(from, to));
  }
  return low <= high;
}

export const qualityCodes = ['hidden-slide', 'comments', 'invalid-frame', 'outside', 'overflow', 'bleed',
  'text-overlap', 'missing-resource', 'broken-link', 'unsupported', 'incomplete'] as const;

export function inspectPptxQuality(presentation: { slides: readonly Page[]; slideSize: Size }, paths: readonly string[],
  selected: number | undefined, offset: number, limit: number, filter?: unknown) {
  if (filter !== undefined && !qualityCodes.some(code => code === filter)) throw new TypeError('未知的页面检查类型。');
  const size = presentation.slideSize;
  const viewport = corners(size);
  const pageIds = new Set(presentation.slides.map(page => page.id));
  const resources = new Set(paths);
  const totals: Record<string, number> = {};
  const items: Issue[] = [];
  let total = 0, pages = 0, drawings = 0, testedPairs = 0, skippedHidden = 0, complete = true;
  function add(issue: Issue) {
    totals[issue.code] = (totals[issue.code] ?? 0) + 1;
    if (filter !== undefined && filter !== issue.code) return;
    if (total >= offset && items.length < limit) items.push(issue);
    total++;
  }

  for (const [index, page] of presentation.slides.entries()) {
    if (selected !== undefined && selected !== index) continue;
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
        const subject = { ...location, shapeId: shape.id, name: shape.name?.slice(0, 120),
          nodeId: 'pptx:shape:' + page.id + ':' + shape.id, groupPath: parents };
        for (const [trigger, action] of [['click', shape.clickAction], ['hover', shape.hoverAction]] as const) {
          if (action?.kind === 'unresolved' || action?.kind === 'slide' && (!action.targetSlideId || !pageIds.has(action.targetSlideId))) {
            add({ ...subject, code: 'broken-link', severity: 'error', trigger, targetSlideId: action.targetSlideId });
          }
        }
        if (typeof shape.resourceId === 'string' && !resources.has(shape.resourceId)) {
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
          const child = childDrawingFrame(frame, shape.id, transform, shape.childBounds as DrawingBounds | undefined);
          if (child.toPage) visit(shape.children, child, [...parents, shape.id]);
          else add({ ...subject, code: 'invalid-frame', severity: 'warning' });
          continue;
        }
        const points = corners(bounds).map(p => convertDrawingPoint(pointInParent(transform, p), frame, pageFrame))
          .filter((p): p is Point => !!p);
        if (points.length !== 4) { add({ ...subject, code: 'invalid-frame', severity: 'warning' }); continue }
        const box = envelope(points);
        const excess = { left: Math.max(0, Math.round(-box.x)), top: Math.max(0, Math.round(-box.y)),
          right: Math.max(0, Math.round(box.x + box.width - size.width)), bottom: Math.max(0, Math.round(box.y + box.height - size.height)) };
        const visible = clip(points, viewport);
        const visibleArea = Math.abs(area(visible));
        const fullArea = Math.abs(area(points));
        if (Object.values(excess).some(amount => amount > 0)) {
          const outside = fullArea < 1 ? !lineIntersects(points[0]!, points[2]!, size) : visibleArea < 1;
          const bleed = !outside && !shape.text?.trim() && (shape.decorative === true ||
            box.x <= 0 && box.y <= 0 && box.width + box.x >= size.width && box.height + box.y >= size.height);
          add({ ...subject, code: outside ? 'outside' : bleed ? 'bleed' : 'overflow',
            severity: outside ? 'error' : bleed ? 'info' : 'warning', bounds: box, excess,
            visibleRatio: fullArea >= 1 ? Math.min(1, visibleArea / fullArea) : undefined });
        }
        if (shape.text?.trim() && shape.decorative !== true && visibleArea >= 1) {
          texts.push({ subject, layer, box: envelope(visible), polygon: visible, area: visibleArea });
        }
      }
    }
    visit(page.elements, pageFrame, []);
    texts.sort((a, b) => a.box.x - b.box.x || a.layer - b.layer);
    // Keep worst-case work bounded even for thousands of coincident labels.
    if (!complete) continue;
    pairs: for (let i = 0; i < texts.length; i++) {
      const first = texts[i]!;
      for (let j = i + 1; j < texts.length; j++) {
        const second = texts[j]!;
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
        add({ ...lower.subject, code: 'text-overlap', severity: 'warning', otherShapeId: upper.subject.shapeId,
          otherNodeId: upper.subject.nodeId, ratio, lowerFraction: Math.min(1, intersection / lower.area),
          upperFraction: Math.min(1, intersection / upper.area), basis: 'visible-text-frames' });
      }
    }
  }
  return { pages, drawings, skippedHidden, testedPairs, complete, totals, units: 'EMU', textFrameOverlapThreshold: 0.05,
    unchecked: ['glyph-coverage', 'text-overflow', 'pixel-occlusion', 'external-file-availability', 'inherited-drawings'],
    issues: { total, offset, items, ...(offset + items.length < total ? { nextOffset: offset + items.length } : {}) } };
}
