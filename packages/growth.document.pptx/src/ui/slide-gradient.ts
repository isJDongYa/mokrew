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
import { itemAt, numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';

type Point = { x: number; y: number };
type Region = { x: number; y: number; width: number; height: number };
type Texture = { url: string; decoded: Promise<void> };
type Stop = { offset: number; color: string; alpha: number };
type Segment = { a: Point; b: Point };
type PaintFrame = { region: Region; transform?: string; fromShape: (point: Point) => Point };

const svgNamespace = 'http://www.w3.org/2000/svg';
const half = { l: 50, t: 50, r: 50, b: 50 };
const rayCount = 512;
const rampSteps = 4096;
const textures = new Map<string, Texture>();
let nextGradient = 0;

function svg<K extends keyof SVGElementTagNameMap>(tag: K, attributes: Record<string, string | number> = {}) {
  const element = document.createElementNS(svgNamespace, tag);
  for (const [name, value] of Object.entries(attributes)) element.setAttribute(name, String(value));
  return element;
}

const clamp = (value: number) => Math.max(0, Math.min(1, value));

function gradientFrame(width: number, height: number, paint: Fields, rotation: number, orientation?: DOMMatrixReadOnly): PaintFrame {
  const identity = (point: Point) => point;
  if (paint.rotateWithShape !== false || !rotation && (!orientation || orientation.isIdentity)) {
    return { region: { x: 0, y: 0, width, height }, fromShape: identity };
  }
  const matrix = orientation ?? new DOMMatrix().rotate(rotation);
  const inverse = matrix.inverse();
  const frameWidth = Math.abs(matrix.a * width) + Math.abs(matrix.c * height);
  const frameHeight = Math.abs(matrix.b * width) + Math.abs(matrix.d * height);
  return {
    region: { x: -frameWidth / 2, y: -frameHeight / 2, width: frameWidth, height: frameHeight },
    transform: 'matrix(' + [inverse.a, inverse.b, inverse.c, inverse.d, width / 2, height / 2].join(' ') + ')',
    fromShape: ({ x, y }) => matrix.transformPoint({ x: x - width / 2, y: y - height / 2 }),
  };
}

function inset(rectangle: Region, offsets: Fields): Region {
  const left = numeric(offsets.l) / 100;
  const right = numeric(offsets.r) / 100;
  const top = numeric(offsets.t) / 100;
  const bottom = numeric(offsets.b) / 100;
  return {
    x: rectangle.x + rectangle.width * left, y: rectangle.y + rectangle.height * top,
    width: rectangle.width * (1 - left - right), height: rectangle.height * (1 - top - bottom),
  };
}

function linearPaint(defs: SVGDefsElement, id: string, paint: Fields, stops: Stop[], tile: Region, transform?: string) {
  const angle = numeric(paint.angle) * Math.PI / 180;
  const x = Math.cos(angle) * (paint.scaled === true ? tile.width : 1);
  const y = Math.sin(angle) * (paint.scaled === true ? tile.height : 1);
  const length = Math.hypot(x, y);
  const dx = x / length, dy = y / length;
  const radius = (Math.abs(dx * tile.width) + Math.abs(dy * tile.height)) / 2;
  const cx = tile.x + tile.width / 2, cy = tile.y + tile.height / 2;
  const gradient = svg('linearGradient', {
    id, gradientUnits: 'userSpaceOnUse', 'color-interpolation': 'sRGB',
    x1: cx - dx * radius, y1: cy - dy * radius, x2: cx + dx * radius, y2: cy + dy * radius,
    ...(transform ? { gradientTransform: transform } : {}),
  });
  for (const stop of stops) gradient.append(svg('stop', {
    offset: (stop.offset * 100) + '%', 'stop-color': stop.color, 'stop-opacity': stop.alpha,
  }));
  defs.append(gradient);
  return 'url(#' + id + ')';
}

function colorRamp(stops: Stop[]) {
  const ramp = new Uint8ClampedArray((rampSteps + 1) * 4);
  const colors = stops.map(({ offset, color, alpha }) => ({
    offset,
    channels: [1, 3, 5].map(index => Number.parseInt(color.slice(index, index + 2), 16)).concat(alpha * 255),
  }));
  let stop = 0;
  for (let sample = 0; sample <= rampSteps; sample++) {
    const offset = sample / rampSteps;
    while (stop + 1 < colors.length && itemAt(colors, stop + 1).offset <= offset) stop++;
    const start = itemAt(colors, stop);
    const end = colors[stop + 1] ?? start;
    const weight = end.offset > start.offset ? clamp((offset - start.offset) / (end.offset - start.offset)) : 0;
    for (let channel = 0; channel < 4; channel++) {
      ramp[sample * 4 + channel] = itemAt(start.channels, channel) * (1 - weight) + itemAt(end.channels, channel) * weight;
    }
  }
  return ramp;
}

function contourSegments(outlines: string[], frame: PaintFrame): Segment[] {
  const { region } = frame;
  const toTile = (point: Point) => {
    const fitted = frame.fromShape(point);
    return { x: (fitted.x - region.x) / region.width, y: (fitted.y - region.y) / region.height };
  };
  return outlines.flatMap(outline => (outline.match(/M[^M]+/gu) ?? []).flatMap(subpath => {
    const corners = [...subpath.matchAll(/[ML] (\S+) (\S+)/gu)];
    const vertices: Point[] = corners.map(([, x, y]) => ({ x: Number(x), y: Number(y) }));
    if (/[ACQ]/u.test(subpath)) {
      const path = svg('path', { d: subpath });
      const length = path.getTotalLength();
      const samples = Math.min(512, Math.max(16, Math.ceil(length / Math.min(region.width, region.height) * 64)));
      vertices.splice(0, vertices.length,
        ...Array.from({ length: samples + 1 }, (_, index) => path.getPointAtLength(index / samples * length)));
    }
    const points = vertices.map(toTile);
    return points.flatMap((a, index) => {
      const b = itemAt(points, (index + 1) % points.length);
      return a.x === b.x && a.y === b.y ? [] : [{ a, b }];
    });
  }));
}

function rayIntersections(segments: Segment[], focus: Point) {
  return Array.from({ length: rayCount }, (_, index) => {
    const direction = 2 * Math.PI * index / rayCount;
    const dx = Math.cos(direction), dy = Math.sin(direction);
    return segments.flatMap(({ a, b }) => {
      const sx = b.x - a.x, sy = b.y - a.y;
      const ax = a.x - focus.x, ay = a.y - focus.y;
      if ((dx * ay - dy * ax > 0) === (dx * (b.y - focus.y) - dy * (b.x - focus.x) > 0)) return [];
      const denominator = dx * sy - dy * sx;
      const distance = (ax * sy - ay * sx) / denominator;
      return distance > 0 ? [distance] : [];
    }).sort((a, b) => a - b);
  });
}

function paintPosition(mode: string, focus: Region, segments: Segment[]): (x: number, y: number) => number {
  const right = focus.x + Math.max(0, focus.width), bottom = focus.y + Math.max(0, focus.height);
  const axis = (value: number, begin: number, end: number) => {
    if (value < begin) return (begin - value) / Math.max(begin, Number.EPSILON);
    if (value > end) return (value - end) / Math.max(1 - end, Number.EPSILON);
    return 0;
  };
  const center = { x: (focus.x + right) / 2, y: (focus.y + bottom) / 2 };
  const rays = mode === 'shape' && segments.length ? rayIntersections(segments, center) : undefined;
  return (x, y) => {
    if (x >= focus.x && x <= right && y >= focus.y && y <= bottom) return 0;
    const horizontal = axis(x, focus.x, right);
    const vertical = axis(y, focus.y, bottom);
    if (mode === 'circle') return Math.hypot(horizontal, vertical);
    if (!rays) return Math.max(horizontal, vertical);

    // Follow the contour on the ray through the sample. Later crossings bound
    // separate lobes when a custom path has a concavity or an interior hole.
    const dx = x - center.x, dy = y - center.y;
    const angle = Math.atan2(dy, dx) * rayCount / (2 * Math.PI);
    const distance = Math.hypot(dx, dy);
    const localStart = Math.min(dx ? (right - focus.x) / 2 / Math.abs(dx) : Infinity,
      dy ? (bottom - focus.y) / 2 / Math.abs(dy) : Infinity) * distance;
    const ratio = (index: number) => {
      const hits = itemAt(rays, (index + rayCount) % rayCount);
      const edge = hits.findIndex(boundary => boundary >= distance);
      const exit = edge >= 0 ? itemAt(hits, edge) : hits.at(-1);
      if (exit === undefined) return Math.max(horizontal, vertical);
      const start = Math.max(localStart, edge > 0 ? itemAt(hits, edge - 1) : 0);
      return (distance - start) / Math.max(exit - start, Number.EPSILON);
    };
    const previous = Math.floor(angle);
    const weight = angle - previous;
    return ratio(previous) * (1 - weight) + ratio(previous + 1) * weight;
  };
}

function pathTexture(paint: Fields, stops: Stop[], frame: PaintFrame, tile: Region, outlines: string[]): Texture | undefined {
  const path = object(paint.path);
  const mode = stringValue(path.type) || 'shape';
  const offsets = path.bounds === undefined ? half : object(path.bounds);
  const focus = inset({ x: 0, y: 0, width: 1, height: 1 }, offsets);
  const size = Math.max(tile.width, tile.height);
  const width = Math.max(8, Math.round(tile.width / size * 480));
  const height = Math.max(8, Math.round(tile.height / size * 480));
  const key = JSON.stringify([mode, focus, width, height, stops,
    mode === 'shape' ? [outlines, frame.transform, frame.region] : null]);
  const cached = textures.get(key);
  if (cached) return cached;
  const canvas = document.createElement('canvas');
  canvas.width = width;
  canvas.height = height;
  const context = canvas.getContext('2d');
  if (!context) return;
  const pixels = context.createImageData(width, height);
  const { data } = pixels;
  const ramp = colorRamp(stops);
  const position = paintPosition(mode, focus, mode === 'shape' ? contourSegments(outlines, frame) : []);
  for (let row = 0; row < height; row++) for (let column = 0; column < width; column++) {
    const sample = Math.round(clamp(position((column + .5) / width, (row + .5) / height)) * rampSteps) * 4;
    const offset = (row * width + column) * 4;
    for (let channel = 0; channel < 4; channel++) data[offset + channel] = itemAt(ramp, sample + channel);
  }
  context.putImageData(pixels, 0, 0);
  const url = canvas.toDataURL('image/png');
  const image = new Image();
  image.src = url;
  const texture = { url, decoded: image.decode() };
  // A detached thumbnail may never wait on its image. Print/export shares the
  // same decoder and awaits it through the existing slide asset readiness scope.
  void texture.decoded.catch(() => {});
  if (textures.size >= 24) {
    const oldest = textures.keys().next();
    if (!oldest.done) textures.delete(oldest.value);
  }
  textures.set(key, texture);
  return texture;
}

export function slideGradientPaint(defs: SVGDefsElement, paint: Fields, width: number, height: number,
  rotation: number, outlines: string[], orientation?: DOMMatrixReadOnly,
  track?: (request: Promise<unknown>) => void): string | undefined {
  const stops = records(paint.stops).flatMap(stop => {
    const color = stringValue(stop.color);
    return /^#[0-9a-f]{6}$/iu.test(color) ? [{
      offset: clamp(numeric(stop.position) / 100), color, alpha: clamp(1 - numeric(stop.transparency) / 100),
    }] : [];
  }).sort((a, b) => a.offset - b.offset);
  if (!stops.length || !(width > 0 && height > 0)) return;
  const id = 'slide-gradient-' + ++nextGradient;
  const frame = gradientFrame(width, height, paint, rotation, orientation);
  const insetTile = inset(frame.region, object(paint.tileBounds));
  const tile = insetTile.width > 0 && insetTile.height > 0 ? insetTile : frame.region;
  const path = paint.path !== undefined;
  if (!path && !paint.tileBounds) return linearPaint(defs, id, paint, stops, tile, frame.transform);

  const columns = paint.flip === 'x' || paint.flip === 'xy' ? 2 : 1;
  const rows = paint.flip === 'y' || paint.flip === 'xy' ? 2 : 1;
  const patternWidth = tile.width * columns, patternHeight = tile.height * rows;
  const pattern = svg('pattern', {
    id, patternUnits: 'userSpaceOnUse', x: tile.x, y: tile.y, width: patternWidth, height: patternHeight,
    viewBox: '0 0 ' + patternWidth + ' ' + patternHeight, preserveAspectRatio: 'none',
    ...(frame.transform ? { patternTransform: frame.transform } : {}),
  });
  const texture = path ? pathTexture(paint, stops, frame, tile, outlines) : undefined;
  if (texture) track?.(texture.decoded);
  const dimensions = { width: tile.width, height: tile.height };
  const tileFill = !texture ? linearPaint(defs, id + '-tile', paint, stops, { x: 0, y: 0, ...dimensions }) : '';
  for (let column = 0; column < columns; column++) for (let row = 0; row < rows; row++) {
    const content = texture ? svg('image', { href: texture.url, preserveAspectRatio: 'none', ...dimensions })
      : svg('rect', { fill: tileFill, ...dimensions });
    content.setAttribute('transform', 'translate(' + (2 * column * tile.width) + ' ' + (2 * row * tile.height)
      + ') scale(' + (column ? -1 : 1) + ' ' + (row ? -1 : 1) + ')');
    pattern.append(content);
  }
  defs.append(pattern);
  return 'url(#' + id + ')';
}
