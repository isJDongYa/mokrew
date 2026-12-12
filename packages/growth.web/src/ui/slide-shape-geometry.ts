import { numeric, object, records, stringValue } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';
import { slideGradientPaint } from './slide-gradient.js';

const namespace = 'http://www.w3.org/2000/svg';
const outlineWidths = { sm: 2, med: 3, lg: 5 };
const shade = { lighten: ['white', 40], lightenLess: ['white', 20], darken: ['black', 40], darkenLess: ['black', 20] };
const dashPresets: Record<string, number[]> = {
  dot: [1, 3], dash: [4, 3], lgDash: [8, 3], dashDot: [4, 3, 1, 3],
  lgDashDot: [8, 3, 1, 3], lgDashDotDot: [8, 3, 1, 3, 1, 3],
  sysDash: [3, 1], sysDot: [1, 1], sysDashDot: [3, 1, 1, 1], sysDashDotDot: [3, 1, 1, 1, 1, 1],
};
const endPaths: Record<string,string> = {
  triangle: 'M 0 0 L 1 .5 0 1 Z',
  stealth: 'M 0 0 L 1 .5 0 1 .22 .5 Z',
  diamond: 'M 0 .5 L .5 0 1 .5 .5 1 Z',
  oval: 'M 0 .5 A .5 .5 0 0 1 1 .5 A .5 .5 0 0 1 0 .5 Z',
  arrow: 'M 0 0 L 1 .5 0 1',
};
const hatchPaths: Record<string, [string, number]> = {
  ltHorz: ['M 0 4 H 8', 1], dkHorz: ['M 0 4 H 8', 3], narHorz: ['M 0 2 H 8 M 0 6 H 8', 1],
  ltVert: ['M 4 0 V 8', 1], dkVert: ['M 4 0 V 8', 3], narVert: ['M 2 0 V 8 M 6 0 V 8', 1],
  ltDnDiag: ['M -4 0 L 4 8 M 4 0 L 12 8', 1], dkDnDiag: ['M -4 0 L 4 8 M 4 0 L 12 8', 3],
  wdDnDiag: ['M 0 0 L 8 8 M -8 0 L 0 8 M 8 0 L 16 8', 2],
  ltUpDiag: ['M -4 8 L 4 0 M 4 8 L 12 0', 1], dkUpDiag: ['M -4 8 L 4 0 M 4 8 L 12 0', 3],
  wdUpDiag: ['M 0 8 L 8 0 M -8 8 L 0 0 M 8 8 L 16 0', 2],
  horz: ['M 0 4 H 8', 1], vert: ['M 4 0 V 8', 1],
  cross: ['M 0 4 H 8 M 4 0 V 8', 1],
  diagCross: ['M -4 0 L 4 8 M 4 0 L 12 8 M -4 8 L 4 0 M 4 8 L 12 0', 1],
  upDiag: ['M -4 8 L 4 0 M 4 8 L 12 0', 1], dnDiag: ['M -4 0 L 4 8 M 4 0 L 12 8', 1],
};
const bayer = [0, 8, 2, 10, 12, 4, 14, 6, 3, 11, 1, 9, 15, 7, 13, 5];
let nextPaint = 0;

function svg<K extends keyof SVGElementTagNameMap>(tag: K, attrs: Record<string, string | number> = {}) {
  const node = document.createElementNS(namespace, tag);
  for (const [key, value] of Object.entries(attrs)) node.setAttribute(key, String(value));
  return node;
}

function opacity(value: Fields) {
  return Math.max(0, Math.min(1, 1 - numeric(value.transparency) / 100));
}

function solid(value: Fields) {
  const color = stringValue(value.color);
  return /^#[0-9A-F]{6}$/iu.test(color) ? color : undefined;
}

function patternTile(defs: SVGDefsElement, paint: Fields, pointLength: number): string | undefined {
  const preset = stringValue(paint.preset);
  const density = /^pct(\d+)$/u.exec(preset);
  const hatch = hatchPaths[preset];
  if (!hatch && !density) return;
  const id = 'slide-pattern-' + ++nextPaint;
  const size = 6 * pointLength;
  const tile = svg('pattern', { id, patternUnits: 'userSpaceOnUse', width: size, height: size, viewBox: '0 0 8 8' });
  const foreground = object(paint.foreground), background = object(paint.background);
  tile.append(svg('rect', { width: 8, height: 8, fill: solid(background) ?? '#ffffff', 'fill-opacity': opacity(background) }));
  if (hatch) {
    tile.append(svg('path', { d: hatch[0], fill: 'none', stroke: solid(foreground) ?? '#000000',
      'stroke-opacity': opacity(foreground), 'stroke-width': hatch[1] }));
  } else {
    const threshold = 16 * Number(density![1]) / 100;
    for (const [cell, rank] of bayer.entries()) {
      if (rank < threshold) tile.append(svg('rect', { x: (cell % 4) * 2, y: Math.floor(cell / 4) * 2, width: 2, height: 2,
        fill: solid(foreground) ?? '#000000', 'fill-opacity': opacity(foreground) }));
    }
  }
  defs.append(tile);
  return 'url(#' + id + ')';
}

export function slideBackgroundPattern(fill: Fields, width: number, height: number): string {
  const vector = svg('svg', { viewBox: '0 0 ' + width + ' ' + height, preserveAspectRatio: 'none' });
  const defs = svg('defs');
  const paint = patternTile(defs, fill, 12_700);
  if (!paint) return solid(object(fill.background)) ?? '';
  vector.append(defs, svg('rect', { width, height, fill: paint }));
  const source = new XMLSerializer().serializeToString(vector);
  return 'url("data:image/svg+xml,' + encodeURIComponent(source) + '") center / 100% 100% no-repeat';
}

export function shapePaint(defs: SVGDefsElement, paint: Fields, width: number, height: number,
  shapeRotation: number, resourceUrl: (resource: string) => Promise<string>, fallback = 'none', points = 12_700,
  outlines: string[] = [], orientation?: DOMMatrixReadOnly, track?: (request: Promise<unknown>) => void): string {
  if (paint.kind === 'none') return 'none';
  if (paint.kind === 'gradient') return slideGradientPaint(defs, paint, width, height, shapeRotation, outlines, orientation, track) ?? fallback;
  if (paint.kind === 'pattern') return patternTile(defs, paint, points) ?? solid(object(paint.background)) ?? fallback;
  if (paint.kind === 'image' && typeof paint.resourceId === 'string') {
    const id = 'slide-image-fill-' + ++nextPaint;
    const tile = object(paint.tile);
    const tiled = paint.mode === 'tile';
    const tileWidth = tiled ? Math.max(1, (numeric(paint.width) || width) * (numeric(tile.scaleX) || 100) / 100) : width;
    const tileHeight = tiled ? Math.max(1, (numeric(paint.height) || height) * (numeric(tile.scaleY) || 100) / 100) : height;
    const pattern = svg('pattern', { id, patternUnits: 'userSpaceOnUse', width: tileWidth, height: tileHeight,
      x: numeric(tile.offsetX), y: numeric(tile.offsetY) });
    const image = svg('image', { width: tileWidth, height: tileHeight, preserveAspectRatio: 'none' });
    void resourceUrl(paint.resourceId).then(url => image.setAttribute('href', url)).catch(() => {});
    pattern.append(image);
    defs.append(pattern);
    return 'url(#' + id + ')';
  }
  const color = solid(paint);
  return color ? opacity(paint) === 1 ? color : 'color-mix(in srgb, ' + color + ' ' + (opacity(paint) * 100) + '%, transparent)' : fallback;
}

function lineMarker(defs: SVGDefsElement, end: Fields, stroke: string) {
  const type = stringValue(end.type);
  const d = endPaths[type];
  if (!d || stroke === 'none') return;
  const dimension = (value: unknown) => outlineWidths[stringValue(value) as keyof typeof outlineWidths] ?? 3;
  const id = 'slide-line-end-' + ++nextPaint;
  const marker = svg('marker', { id, markerWidth: dimension(end.length), markerHeight: dimension(end.width),
    viewBox: '0 0 1 1', refX: 1, refY: .5, orient: 'auto-start-reverse' });
  marker.style.overflow = 'visible';
  marker.append(svg('path', { d, fill: type === 'arrow' ? 'none' : stroke,
    ...(type === 'arrow' ? { stroke, 'stroke-width': .14, 'stroke-linejoin': 'round' } : {}) }));
  defs.append(marker);
  return 'url(#' + id + ')';
}

export function slideShapeGeometry(shape: Fields, effectiveFill: Fields, pointSize: (value: number) => string,
  resourceUrl: (resource: string) => Promise<string>, orientation?: DOMMatrixReadOnly,
  track?: (request: Promise<unknown>) => void): SVGSVGElement | undefined {
  const geometry = object(shape.geometry);
  const view = object(geometry.view);
  const width = numeric(view.width), height = numeric(view.height);
  const paths = records(geometry.paths);
  if (!(width > 0 && height > 0 && paths.length)) return;
  const vector = svg('svg', { viewBox: '0 0 ' + width + ' ' + height, preserveAspectRatio: 'none', 'aria-hidden': 'true' });
  vector.classList.add('office-slide-geometry');
  if (shape.type === 'connector') vector.classList.add('office-slide-connector');
  vector.dataset.geometry = stringValue(geometry.preset ?? geometry.kind);
  const defs = svg('defs');
  vector.append(defs);
  const line = object(shape.line);
  const thickness = numeric(line.width) || (shape.type === 'connector' ? .75 : 0);
  const outlines = effectiveFill.kind === 'gradient' || line.kind === 'gradient' ? paths.filter(path => path.fill !== 'none').map(path => stringValue(path.d)) : [];
  const fill = shapePaint(defs, effectiveFill, width, height, numeric(shape.rotation), resourceUrl, 'none', 12_700, outlines, orientation, track);
  const stroke = shapePaint(defs, line, width, height, numeric(shape.rotation),
    resourceUrl, shape.type === 'connector' ? '#4f6381' : 'none', 12_700, outlines, orientation, track);
  const custom = records(line.dashPattern);
  const dash = custom.length ? custom.flatMap(segment => [numeric(segment.dash) / 100, numeric(segment.gap) / 100])
    : dashPresets[stringValue(line.dash)] ?? [];
  const head = lineMarker(defs, object(line.headEnd), stroke);
  const tail = lineMarker(defs, object(line.tailEnd), stroke);
  for (const path of paths) {
    const outline = svg('path', { d: stringValue(path.d) });
    const fillMode = stringValue(path.fill);
    const tint = shade[fillMode as keyof typeof shade];
    outline.style.fill = fillMode === 'none' ? 'none'
      : tint && fill.startsWith('#') ? 'color-mix(in srgb, ' + fill + ', ' + tint[0] + ' ' + tint[1] + '%)' : fill;
    if (path.stroke !== false && stroke !== 'none') {
      outline.style.stroke = stroke;
      outline.style.strokeWidth = pointSize(thickness || .75);
      outline.setAttribute('vector-effect', 'non-scaling-stroke');
      if (dash.length) outline.style.strokeDasharray = dash.map(value => pointSize(value * (thickness || .75))).join(' ');
      outline.setAttribute('stroke-linecap', line.cap === 'rnd' ? 'round' : line.cap === 'sq' ? 'square' : 'butt');
      outline.setAttribute('stroke-linejoin', line.join === 'round' || line.join === 'bevel' ? line.join : 'miter');
      if (typeof line.miterLimit === 'number') outline.setAttribute('stroke-miterlimit', String(Math.max(1, line.miterLimit / 100)));
      if (head) outline.setAttribute('marker-start', head);
      if (tail) outline.setAttribute('marker-end', tail);
    }
    vector.append(outline);
  }
  return vector;
}

export function mountSlideStrokeHitArea(vector: SVGSVGElement, signal: AbortSignal): void {
  const area = svg('g');
  area.classList.add('office-slide-stroke-hit');
  const paths = [...vector.querySelectorAll<SVGPathElement>(':scope > path')].flatMap(path => {
    if (!path.style.stroke || path.style.stroke === 'none') return [];
    const hit = svg('path', {
      d: path.getAttribute('d') ?? '', stroke: 'transparent', 'stroke-width': 8,
      'stroke-linecap': 'round', 'stroke-linejoin': 'round', 'vector-effect': 'non-scaling-stroke', fill: 'none',
    });
    area.append(hit);
    return [{ path, hit }];
  });
  if (!paths.length) return;
  vector.append(area);
  const geometry = new MutationObserver(() => {
    for (const { path, hit } of paths) hit.setAttribute('d', path.getAttribute('d') ?? '');
  });
  for (const { path } of paths) geometry.observe(path, { attributes: true, attributeFilter: ['d'] });
  signal.addEventListener('abort', () => { geometry.disconnect(); area.remove() }, { once: true });
}
