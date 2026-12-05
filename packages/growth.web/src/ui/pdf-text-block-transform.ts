import { element } from './dom.js';

type Point = { x: number; y: number };
type Box = [left: number, bottom: number, right: number, top: number];
type Handle = 'move' | 'start' | 'end';

export type PdfTextBlockTransformChange = { dx?: number; dy?: number; width?: number };
type TextPreview = {
  text: string;
  fontFamily?: string;
  fontSize?: number;
  fontWeight?: number;
  fontStyle?: 'normal' | 'italic';
  color?: string;
  opacity?: number;
  lineHeight?: number;
};
type Options = {
  block: { bounds: Box; canMove: boolean; canResize: boolean };
  toPaper: (x: number, y: number) => Point;
  fromScreen: (x: number, y: number) => Point;
  commit: (change: PdfTextBlockTransformChange) => Promise<void>;
  labels: { move: string; resizeStart: string; resizeEnd: string };
  preview?: TextPreview;
  signal?: AbortSignal;
};

const percent = (fraction: number) => `${fraction * 100}%`;

function changeFor(handle: Handle, bounds: Box, dx: number, dy: number): PdfTextBlockTransformChange {
  if (handle === 'move') return { dx, dy };
  const currentWidth = bounds[2] - bounds[0];
  const width = Math.max(1, currentWidth + (handle === 'end' ? dx : -dx));
  return handle === 'start' ? { dx: currentWidth - width, width } : { width };
}

function adjusted(bounds: Box, change: PdfTextBlockTransformChange): Box {
  const [left, bottom, right, top] = bounds;
  const x = change.dx ?? 0, y = change.dy ?? 0;
  return [left + x, bottom + y, left + x + (change.width ?? right - left), top + y];
}

export function createPdfTextBlockTransform({ block, toPaper, fromScreen, commit, labels, preview, signal }: Options): HTMLDivElement {
  const frame = element('div', 'pdf-text-block-transform');
  const outline = element('span', 'pdf-text-block-transform-outline');
  frame.append(outline);
  const ghost = preview?.text ? element('div','pdf-text-block-transform-ghost',preview.text) : undefined;
  if (ghost && preview) {
    ghost.hidden = true;
    ghost.setAttribute('aria-hidden','true');
    if (preview.fontFamily) ghost.style.fontFamily = preview.fontFamily;
    if (preview.fontWeight) ghost.style.fontWeight = String(preview.fontWeight);
    if (preview.fontStyle) ghost.style.fontStyle = preview.fontStyle;
    if (preview.color) ghost.style.color = preview.color;
    if (preview.opacity !== undefined) ghost.style.opacity = String(preview.opacity);
    frame.prepend(ghost);
  }
  let bounds = block.bounds;
  let pending = false;
  type PointerDrag = { id: number; button: HTMLButtonElement; screen: Point; source: Point; moved: boolean };
  let drag: PointerDrag | undefined;
  const handles = new Map<Handle, HTMLButtonElement>();
  function mark(button: HTMLElement, { x, y }: Point) {
    button.style.left = percent(x);
    button.style.top = percent(y);
  }
  function draw(box: Box, draft = false) {
    const [left, bottom, right, top] = box;
    const corners = [toPaper(left, bottom), toPaper(left, top), toPaper(right, bottom), toPaper(right, top)];
    const xs = corners.map(({ x }) => x), ys = corners.map(({ y }) => y);
    const minX = Math.min(...xs), minY = Math.min(...ys), maxX = Math.max(...xs), maxY = Math.max(...ys);
    mark(outline, {x:minX,y:minY});
    outline.style.width = percent(maxX - minX);
    outline.style.height = percent(maxY - minY);
    const move = handles.get('move');
    if (move) mark(move, { x: (minX + maxX) / 2, y: minY });
    const center = (bottom + top) / 2;
    const front = toPaper(left, center), back = toPaper(right, center);
    frame.classList.toggle('pdf-text-block-transform-vertical', Math.abs(front.y - back.y) > Math.abs(front.x - back.x));
    const start = handles.get('start'), end = handles.get('end');
    if (start) mark(start, front);
    if (end) mark(end, back);
    if (!ghost || !preview) return;
    ghost.hidden = !draft;
    if (!draft) return;
    const [, origin, , endTop] = corners;
    const alongX = (endTop!.x - origin!.x) * frame.clientWidth;
    const alongY = (endTop!.y - origin!.y) * frame.clientHeight;
    const topToBottom = Math.hypot((corners[0]!.x - origin!.x) * frame.clientWidth,
      (corners[0]!.y - origin!.y) * frame.clientHeight);
    const scale = topToBottom / Math.max(.001, top - bottom);
    const fontSize = preview.fontSize && preview.fontSize > 0 ? preview.fontSize : 12;
    mark(ghost, origin!);
    ghost.style.width = Math.hypot(alongX, alongY) + 'px';
    ghost.style.minHeight = topToBottom + 'px';
    ghost.style.transform = 'rotate(' + Math.atan2(alongY, alongX) + 'rad)';
    ghost.style.fontSize = fontSize * scale + 'px';
    ghost.style.lineHeight = (preview.lineHeight && preview.lineHeight > 0 ? preview.lineHeight : fontSize * 1.2) * scale + 'px';
  }

  function resetDrag() {
    const current = drag;
    drag = undefined;
    delete frame.dataset.pdfTextBlockDragging;
    if (current?.button.hasPointerCapture(current.id)) current.button.releasePointerCapture(current.id);
  }
  async function apply(change: PdfTextBlockTransformChange) {
    if (!frame.isConnected || signal?.aborted) return;
    const next = adjusted(bounds, change);
    if (next.every((value, index) => Math.abs(value - bounds[index]!) < .000001)) return;
    pending = true;
    frame.setAttribute('aria-busy', 'true');
    draw(next,true);
    try {
      await commit(change);
      bounds = next;
    } catch {
      // The dispatching view owns the error message and the validated snapshot.
    } finally {
      pending = false;
      frame.removeAttribute('aria-busy');
      draw(bounds);
    }
  }

  function install(kind: Handle, label: string) {
    const button = element('button', 'pdf-text-block-transform-handle');
    button.type = 'button';
    button.dataset.pdfTextBlockHandle = kind;
    button.setAttribute('aria-label', label);
    button.title = label;
    handles.set(kind, button);
    frame.append(button);
    button.addEventListener('pointerdown', event => {
      if (event.button !== 0 || pending || drag || signal?.aborted) return;
      event.preventDefault();
      event.stopPropagation();
      button.setPointerCapture(event.pointerId);
      drag = { id:event.pointerId,button,screen:{x:event.clientX,y:event.clientY},source:fromScreen(event.clientX,event.clientY),moved:false };
    }, {signal});
    button.addEventListener('pointermove', event => {
      if (drag?.id !== event.pointerId) return;
      const { screen, source } = drag;
      if (!drag.moved && Math.hypot(event.clientX - screen.x, event.clientY - screen.y) < 3) return;
      const end = fromScreen(event.clientX, event.clientY);
      drag.moved = true;
      frame.dataset.pdfTextBlockDragging = kind;
      draw(adjusted(bounds, changeFor(kind, bounds, end.x - source.x, end.y - source.y)),true);
    }, {signal});
    button.addEventListener('pointerup', event => {
      if (drag?.id !== event.pointerId) return;
      event.stopPropagation();
      const { screen, source } = drag;
      const moved = drag.moved || Math.hypot(event.clientX - screen.x, event.clientY - screen.y) >= 3;
      const end = moved ? fromScreen(event.clientX, event.clientY) : undefined;
      resetDrag();
      if (end) void apply(changeFor(kind, bounds, end.x - source.x, end.y - source.y));
    }, {signal});
    for (const kind of ['pointercancel','lostpointercapture'] as const) {
      button.addEventListener(kind, event => {
        if (drag?.id !== event.pointerId) return;
        resetDrag();
        draw(bounds);
      }, {signal});
    }
    button.addEventListener('keydown', event => {
      if (event.key === 'Escape' && drag) {
        event.preventDefault();
        event.stopPropagation();
        resetDrag();
        draw(bounds);
        return;
      }
      if (pending || drag || signal?.aborted || !['ArrowLeft','ArrowRight','ArrowUp','ArrowDown'].includes(event.key)) return;
      event.preventDefault();
      event.stopPropagation();
      const step = event.shiftKey ? 10 : 1;
      const dx = event.key === 'ArrowLeft' ? -step : event.key === 'ArrowRight' ? step : 0;
      const dy = event.key === 'ArrowUp' ? step : event.key === 'ArrowDown' ? -step : 0;
      void apply(changeFor(kind, bounds, kind === 'move' ? dx : dx || dy, dy));
    }, {signal});
    button.addEventListener('click', event => event.stopPropagation(), {signal});
  }

  if (block.canMove) install('move', labels.move);
  if (block.canResize) {
    install('start', labels.resizeStart);
    install('end', labels.resizeEnd);
  }
  signal?.addEventListener('abort', resetDrag, {once:true});
  draw(bounds);
  return frame;
}
