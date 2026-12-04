export type PdfDrawingMode = 'ink' | 'arrow' | 'distance' | 'area' | 'redaction-area' | 'redaction-move';
type Point = { x: number; y: number };
export type PdfDrawing = { page: number; points: Point[] };
type Box = [number, number, number, number];
export type PdfDrawingSelection = { page: number; rect: Box };
type Target = { page: number; stage: HTMLElement; point: Point; bounds: Box; toPaper: (point: Point) => Point };

export function bindPdfAnnotationDrawing(viewport: HTMLElement, signal: AbortSignal, locate: (event: PointerEvent | MouseEvent) => Target | undefined) {
  const namespace = 'http://www.w3.org/2000/svg';
  let work: { mode: PdfDrawingMode; finish: (drawing: PdfDrawing) => void; target?: Target; pointer?: number; points: Point[]; selection?: PdfDrawingSelection } | undefined;
  const overlay = document.createElementNS(namespace, 'svg');
  overlay.classList.add('pdf-annotation-sketch');
  overlay.setAttribute('aria-hidden', 'true');
  overlay.setAttribute('viewBox', '0 0 1000 1000');
  overlay.setAttribute('preserveAspectRatio', 'none');
  const trace = document.createElementNS(namespace, 'polyline');
  overlay.append(trace);
  function endPoint(point: Point): Point {
    const first = work?.points[0];
    const box = work?.selection?.rect;
    const bounds = work?.target?.bounds;
    if (!first || !box || !bounds) return point;
    return {
      x: first.x + Math.max(bounds[0] - box[0], Math.min(bounds[2] - box[2], point.x - first.x)),
      y: first.y + Math.max(bounds[1] - box[1], Math.min(bounds[3] - box[3], point.y - first.y)),
    };
  }
  function paint(points: Point[]) {
    const target = work?.target;
    if (!target) return;
    const mode = work!.mode;
    let shape = mode === 'area' && points.length > 2 ? [...points, points[0]!] : points;
    const first = points[0], last = points.at(-1);
    if ((mode === 'redaction-area' || mode === 'redaction-move') && first && last) {
      const box = work?.selection?.rect;
      const dx = last.x - first.x, dy = last.y - first.y;
      const [x1, y1, x2, y2] = box ? [box[0] + dx, box[1] + dy, box[2] + dx, box[3] + dy]
        : [first.x, first.y, last.x, last.y];
      shape = [{ x: x1, y: y1 }, { x: x2, y: y1 }, { x: x2, y: y2 }, { x: x1, y: y2 }, { x: x1, y: y1 }];
    }
    trace.setAttribute('points', shape.map(point => {
      const { x, y } = target.toPaper(point);
      return `${1000 * x},${1000 * y}`;
    }).join(' '));
    overlay.dataset.area = String(mode === 'area' || mode === 'redaction-area' || mode === 'redaction-move');
    if (overlay.parentElement !== target.stage) target.stage.append(overlay);
  }
  function cancel() {
    work = undefined;
    overlay.remove();
    delete viewport.dataset.pdfDrawing;
  }
  function finish() {
    const current = work;
    if (!current?.target) return cancel();
    const minimum = current.mode === 'area' ? 3 : 2;
    const unique = new Set(current.points.map(point => `${point.x}:${point.y}`));
    if (unique.size < minimum) return;
    if (current.mode === 'redaction-area') {
      const [first, last] = current.points;
      if (!first || !last || Math.abs(last.x - first.x) < 1 || Math.abs(last.y - first.y) < 1) return;
    }
    cancel();
    current.finish({ page: current.target.page, points: current.points });
  }
  function append(point: Point) {
    const last = work?.points.at(-1);
    if (work && work.points.length < 4096 && (!last || Math.hypot(last.x - point.x, last.y - point.y) >= .4)) work.points.push(point);
  }
  const stop = (event: Event) => { event.preventDefault(); event.stopImmediatePropagation() };
  viewport.addEventListener('pointerdown', event => {
    if (!work || event.button !== 0) return;
    stop(event);
    const target = locate(event);
    if (!target || work.target && work.target.stage !== target.stage) return;
    if (work.selection) {
      const [left, bottom, right, top] = work.selection.rect;
      const { x, y } = target.point;
      if (target.page !== work.selection.page || x < left || x > right || y < bottom || y > top) return;
    }
    work.target = target;
    if (work.mode !== 'area') {
      work.points = [];
      work.pointer = event.pointerId;
      try { target.stage.setPointerCapture(event.pointerId) } catch { /* A synthetic event has no active pointer. */ }
    }
    append(target.point);
    paint(work.points);
  }, { capture: true, signal });
  viewport.addEventListener('pointermove', event => {
    if (!work?.target || work.mode !== 'area' && work.pointer !== event.pointerId) return;
    const target = locate(event);
    if (!target || target.page !== work.target.page) return;
    stop(event);
    if (work.mode === 'ink') append(target.point);
    paint(work.mode === 'ink' ? work.points : [...work.points, endPoint(target.point)]);
  }, { capture: true, signal });
  viewport.addEventListener('pointerup', event => {
    if (!work) return;
    stop(event);
    if (work.mode === 'area' || work.pointer !== event.pointerId) return;
    const target = locate(event);
    work.pointer = undefined;
    if (target && target.page === work.target?.page) append(endPoint(target.point));
    finish();
  }, { capture: true, signal });
  viewport.addEventListener('pointercancel', () => { if (work) cancel() }, { signal });
  viewport.addEventListener('dblclick', event => { if (work?.mode === 'area') { stop(event); finish() } }, { capture: true, signal });
  window.addEventListener('keydown', event => {
    if (!work || event.key !== 'Escape' && (event.key !== 'Enter' || work.mode !== 'area')) return;
    stop(event);
    if (event.key === 'Escape') cancel();
    else finish();
  }, { capture: true, signal });
  signal.addEventListener('abort', cancel, { once: true });
  return (mode: PdfDrawingMode, onFinish: (drawing: PdfDrawing) => void, selection?: PdfDrawingSelection) => {
    cancel();
    work = { mode, finish: onFinish, points: [], selection };
    viewport.dataset.pdfDrawing = mode;
    window.getSelection()?.removeAllRanges();
  };
}
