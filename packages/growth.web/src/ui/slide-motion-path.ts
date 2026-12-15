import { button, element } from './dom.js';
import { officeLabel } from './office-ribbon.js';
import type { Caption } from './office-ribbon.js';
import { slideGestureReadout } from './slide-canvas-coordinates.js';
import { trackPointer } from './slide-canvas-controls.js';
import type { Workbench } from './web.js';

const svgNamespace = 'http://www.w3.org/2000/svg';
type Point = { x: number; y: number };
type Command = 'M' | 'L' | 'C' | 'Z';
type Segment = { command: Command; points: Point[] };
const pointCounts = { M: 1, L: 1, C: 3, Z: 0 };

function parseMotionPath(source: string): Segment[] | undefined {
  const path = source.trim().toUpperCase().replace(/\s*E$/u, '');
  if (!path.startsWith('M') || path.length > 24_000 || !/^[MLCZ\d.+\-\s]+$/u.test(path)) return;
  const segments: Segment[] = [];
  for (const [, code, coordinates] of path.matchAll(/([MLCZ])([^MLCZ]*)/gu)) {
    const command = code as Command;
    const numbers = coordinates!.match(/[+-]?(?:\d+(?:\.\d*)?|\.\d+)/gu) ?? [];
    if (numbers.length !== pointCounts[command] * 2 || numbers.some(value => Math.abs(Number(value)) > 10)) return;
    const points = Array.from({ length: pointCounts[command] }, (_, index) =>
      ({ x: Number(numbers[index * 2]), y: Number(numbers[index * 2 + 1]) }));
    segments.push({ command, points });
  }
  return segments.length > 1 ? segments : undefined;
}

const serialize = (segments: Segment[]): string => segments.map(segment =>
  [segment.command, ...segment.points.flatMap(point => [point.x, point.y])].join(' ')).join(' ');
const coordinate = (value: number): number => Number(Math.max(-10, Math.min(10, value)).toFixed(6));

export function mountSlideMotionPath(app: Workbench, surface: HTMLElement, target: HTMLElement, source: string,
  signal: AbortSignal, commit: (path: string, handle: string) => void): HTMLElement | undefined {
  const segments = parseMotionPath(source);
  if (!segments || signal.aborted) return;
  const overlay = element('div', 'office-slide-motion-path');
  const svg = document.createElementNS(svgNamespace, 'svg');
  svg.setAttribute('viewBox', '0 0 1 1');
  svg.setAttribute('preserveAspectRatio', 'none');
  svg.setAttribute('aria-hidden', 'true');
  const trace = document.createElementNS(svgNamespace, 'path');
  trace.classList.add('office-slide-motion-trace');
  svg.append(trace);
  const ghost = element('div', 'office-slide-motion-ghost');
  ghost.setAttribute('aria-hidden', 'true');
  overlay.append(svg, ghost);
  const origin = () => {
    const frame = surface.getBoundingClientRect();
    const box = target.getBoundingClientRect();
    const width = box.width / (frame.width || 1), height = box.height / (frame.height || 1);
    const left = (box.left - frame.left) / (frame.width || 1), top = (box.top - frame.top) / (frame.height || 1);
    return { x: left + width / 2, y: top + height / 2, width, height };
  };
  const place = (node: HTMLElement, x: number, y: number) => {
    node.style.left = x * 100 + '%';
    node.style.top = y * 100 + '%';
  };
  const captions: Record<string, Caption> = {
    start: ['路径起点', 'Motion path start'], end: ['路径终点', 'Motion path end'],
    closed: ['闭合路径起终点', 'Closed motion path start and end'],
    vertex: ['路径顶点', 'Motion path vertex'], control: ['曲线控制点', 'Curve control point'],
  };
  const last = segments.at(-1)!;
  const end = last.command === 'Z' ? segments.findLast(segment => segment.command === 'M') : last;
  const handles: { point: Point; node: HTMLButtonElement }[] = [];
  const tangents: { first: Point; last: Point; line: SVGLineElement }[] = [];
  const readout = slideGestureReadout(surface);

  function paint(): void {
    const anchor = origin();
    trace.setAttribute('d', serialize(segments!));
    trace.setAttribute('transform', `translate(${anchor.x} ${anchor.y})`);
    const finish = trace.getPointAtLength(trace.getTotalLength());
    place(ghost, anchor.x + finish.x - anchor.width / 2, anchor.y + finish.y - anchor.height / 2);
    ghost.style.width = anchor.width * 100 + '%';
    ghost.style.height = anchor.height * 100 + '%';
    for (const { point, node } of handles) place(node, anchor.x + point.x, anchor.y + point.y);
    for (const { first, last, line } of tangents) {
      line.setAttribute('x1', String(anchor.x + first.x));
      line.setAttribute('y1', String(anchor.y + first.y));
      line.setAttribute('x2', String(anchor.x + last.x));
      line.setAttribute('y2', String(anchor.y + last.y));
    }
  }

  let previous = segments[0]!.points[0]!;
  let subpath = previous;
  for (const [segmentIndex, segment] of segments.entries()) {
    const points = segment.points;
    if (segment.command === 'C') {
      for (const [first, last] of [[previous, points[0]!], [points[1]!, points[2]!]] as const) {
        const line = document.createElementNS(svgNamespace, 'line');
        line.classList.add('office-slide-motion-tangent');
        tangents.push({ first, last, line });
        svg.prepend(line);
      }
    }
    if (segment.command === 'M') subpath = points[0]!;
    previous = points.at(-1) ?? subpath;
    for (const [index, point] of points.entries()) {
      const type = segmentIndex === 0 && segment === end ? 'closed' : segmentIndex === 0 ? 'start'
        : segment.command === 'C' && index < 2 ? 'control'
          : segment === end ? 'end' : 'vertex';
      const key = segmentIndex + ':' + index;
      const label = officeLabel(app, captions[type]!) + (type === 'vertex' || type === 'control' ? ' ' + (handles.length + 1) : '');
      const handle = button(label, event => event.stopPropagation(), undefined, 'office-slide-motion-handle');
      handle.replaceChildren();
      handle.dataset.slideMotionHandle = type;
      handle.dataset.slideMotionPoint = key;
      handle.title = label;
      handles.push({ point, node: handle });
      overlay.append(handle);

      handle.addEventListener('pointerdown', start => {
        if (start.button !== 0) return;
        start.preventDefault();
        start.stopPropagation();
        handle.focus({ preventScroll: true });
        const rect = surface.getBoundingClientRect();
        if (!rect.width || !rect.height) return;
        const previous = { ...point };
        const value = (event: PointerEvent) => ({
          x: coordinate(previous.x + (event.clientX - start.clientX) / rect.width),
          y: coordinate(previous.y + (event.clientY - start.clientY) / rect.height),
        });
        if (start.isTrusted) handle.setPointerCapture(start.pointerId);
        let moved = false;
        trackPointer(start, signal, (event, preview) => {
          if (!moved && Math.hypot(event.clientX - start.clientX, event.clientY - start.clientY) < 3) return;
          moved = true;
          preview(() => {
            Object.assign(point, value(event));
            paint();
            readout.show(point.x + ' · ' + point.y, event);
          });
        }, event => {
          readout.remove();
          if (handle.hasPointerCapture(start.pointerId)) handle.releasePointerCapture(start.pointerId);
          Object.assign(point, previous);
          // A fast release can be delivered before a coalesced pointermove.
          if (event && (moved || Math.hypot(event.clientX - start.clientX, event.clientY - start.clientY) >= 3)) {
            const next = value(event);
            if (next.x !== point.x || next.y !== point.y) {
              Object.assign(point, next);
              const path = serialize(segments) + ' E';
              Object.assign(point, previous);
              commit(path, key);
            }
          }
          if (overlay.isConnected) paint();
        });
      }, { signal });
      handle.addEventListener('keydown', event => {
        const arrows: Record<string, readonly [number, number]> = {
          ArrowUp: [0, -1], ArrowDown: [0, 1], ArrowLeft: [-1, 0], ArrowRight: [1, 0],
        };
        const direction = arrows[event.key];
        if (!direction) return;
        event.preventDefault();
        event.stopPropagation();
        const step = event.shiftKey ? .01 : .001;
        const previous = { ...point };
        point.x = coordinate(point.x + direction[0] * step);
        point.y = coordinate(point.y + direction[1] * step);
        const path = serialize(segments) + ' E';
        Object.assign(point, previous);
        commit(path, key);
      }, { signal });
    }
  }
  surface.append(overlay);
  const resize = new ResizeObserver(paint);
  resize.observe(surface);
  resize.observe(target);
  signal.addEventListener('abort', () => { resize.disconnect(); overlay.remove() }, { once: true });
  paint();
  return overlay;
}
