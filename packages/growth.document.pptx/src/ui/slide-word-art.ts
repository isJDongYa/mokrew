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
import { drawingTextWarpPaths } from '@mokrew/document/drawing/shape-geometry-core';
import { itemAt, numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeOption } from '@mokrew/document/ui/office-ribbon';
import { shapePaint } from './slide-shape-geometry.js';
import { slideTextOutlineWidth } from './slide-text-paint.js';
import { paintSvgTextEffects } from './slide-text-effects.js';

export const slideTextWarps: readonly OfficeOption[] = [
  ['textNoShape', ['无变形', 'No transform']],
  ['textPlain', ['直线', 'Plain']], ['textStop', ['八边形', 'Octagon']],
  ['textTriangle', ['三角形', 'Triangle']], ['textTriangleInverted', ['倒三角形', 'Inverted triangle']],
  ['textChevron', ['上箭形', 'Chevron']], ['textChevronInverted', ['下箭形', 'Inverted chevron']],
  ['textRingInside', ['内环', 'Inside ring']], ['textRingOutside', ['外环', 'Outside ring']],
  ['textArchUp', ['沿上弧', 'Arch up']], ['textArchDown', ['沿下弧', 'Arch down']],
  ['textCircle', ['沿圆形', 'Circle']], ['textButton', ['沿按钮', 'Button']],
  ['textArchUpPour', ['上弧形', 'Arch up (warp)']], ['textArchDownPour', ['下弧形', 'Arch down (warp)']],
  ['textCirclePour', ['圆形', 'Circle (warp)']], ['textButtonPour', ['按钮形', 'Button (warp)']],
  ['textCurveUp', ['上曲线', 'Curve up']], ['textCurveDown', ['下曲线', 'Curve down']],
  ['textCanUp', ['上弯筒形', 'Can up']], ['textCanDown', ['下弯筒形', 'Can down']],
  ['textWave1', ['波浪一', 'Wave 1']], ['textWave2', ['波浪二', 'Wave 2']],
  ['textDoubleWave1', ['双波浪', 'Double wave']], ['textWave4', ['波浪四', 'Wave 4']],
  ['textInflate', ['鼓起', 'Inflate']], ['textDeflate', ['凹陷', 'Deflate']],
  ['textInflateBottom', ['下侧鼓起', 'Inflate bottom']], ['textDeflateBottom', ['下侧凹陷', 'Deflate bottom']],
  ['textInflateTop', ['上侧鼓起', 'Inflate top']], ['textDeflateTop', ['上侧凹陷', 'Deflate top']],
  ['textDeflateInflate', ['凹凸', 'Deflate-inflate']], ['textDeflateInflateDeflate', ['凹凸凹', 'Deflate-inflate-deflate']],
  ['textFadeRight', ['向右渐缩', 'Fade right']], ['textFadeLeft', ['向左渐缩', 'Fade left']],
  ['textFadeUp', ['向上渐缩', 'Fade up']], ['textFadeDown', ['向下渐缩', 'Fade down']],
  ['textSlantUp', ['向上倾斜', 'Slant up']], ['textSlantDown', ['向下倾斜', 'Slant down']],
  ['textCascadeUp', ['向上层叠', 'Cascade up']], ['textCascadeDown', ['向下层叠', 'Cascade down']],
];

const namespace = 'http://www.w3.org/2000/svg';
function svg<K extends keyof SVGElementTagNameMap>(tag: K, attrs: Record<string, string | number> = {}) {
  const node = document.createElementNS(namespace, tag);
  for (const [key, value] of Object.entries(attrs)) node.setAttribute(key, String(value));
  return node;
}

function appendRuns(container: SVGTextElement | SVGTextPathElement, paragraph: Fields, familyFor: (format: Fields) => string,
  fallbackColor: string, maxSize: number, defs: SVGDefsElement, width: number, height: number,
  resource: (id: string) => Promise<string>) {
  const defaults = object(paragraph.defaultRunProperties);
  const runs = records(paragraph.runs);
  for (const run of runs.length ? runs : [{ text: paragraph.text }]) {
    const format = { ...defaults, ...run, ...object(run.format) };
    const content = stringValue(run.text);
    if (!content) continue;
    const size = Math.min(maxSize, numeric(format.fontSize) || 20);
    const glyphs = svg('tspan', {
      'font-family': familyFor(format), 'font-size': size,
      'font-weight': format.bold ? 700 : 400, 'font-style': format.italic ? 'italic' : 'normal',
      fill: shapePaint(defs, object(format.textPaint), width, height, 0, resource, stringValue(format.color) || fallbackColor, 1),
    });
    const outline = object(format.textOutline);
    const strokeWidth = slideTextOutlineWidth(outline);
    if (outline.kind && strokeWidth > 0) {
      glyphs.setAttribute('stroke', shapePaint(defs, outline, width, height, 0, resource, 'none', 1));
      glyphs.setAttribute('stroke-width', String(strokeWidth));
      glyphs.setAttribute('paint-order', 'stroke fill');
    }
    if (numeric(format.spacing)) glyphs.setAttribute('letter-spacing', String(numeric(format.spacing)));
    if (format.underline && format.underline !== 'none') glyphs.setAttribute('text-decoration', 'underline');
    paintSvgTextEffects(glyphs, defs, format);
    glyphs.textContent = content;
    container.append(glyphs);
  }
}

type Point = { x: number; y: number };
function warpText(target: SVGGElement, defs: SVGDefsElement, source: SVGTextElement,
  top: SVGPathElement, bottom: SVGPathElement, offset: number, fraction: number, bounds: DOMRect) {
  const upper = top.getTotalLength(), lower = bottom.getTotalLength();
  if (!upper || !lower || !bounds.width || !bounds.height) return;
  const sourceId = source.id;
  const left = bounds.x - .1, right = bounds.x + bounds.width + .1;
  const y0 = bounds.y - .1, y1 = bounds.y + bounds.height + .1;
  const steps = Math.min(72, Math.max(20, Math.ceil(Math.max(upper, lower) / 7)));
  const draw = document.createDocumentFragment();
  const blend = (a: Point, b: Point, t: number): Point => ({ x: a.x + (b.x - a.x) * t, y: a.y + (b.y - a.y) * t });
  const pair = (t: number) => {
    const a = top.getPointAtLength(t * upper), b = bottom.getPointAtLength(t * lower);
    return [blend(a, b, offset), blend(a, b, offset + fraction)] as const;
  };
  const triangle = (origin: Point, side: Point, down: Point, x: number, y: number, dx: number, dy: number, clip: string) => {
    const xx = (side.x - origin.x) / dx, xy = (side.y - origin.y) / dx;
    const yx = (down.x - origin.x) / dy, yy = (down.y - origin.y) / dy;
    const id = sourceId + '-segment-' + defs.childNodes.length;
    const mask = svg('clipPath', { id });
    mask.append(svg('polygon', { points: clip }));
    defs.append(mask);
    const use = svg('use', {
      href: '#' + sourceId, 'clip-path': 'url(#' + id + ')',
      transform: `matrix(${xx} ${xy} ${yx} ${yy} ${origin.x - x * xx - y * yx} ${origin.y - x * xy - y * yy})`,
    });
    draw.append(use);
  };
  let [a, c] = pair(0);
  for (let step = 0; step < steps; step++) {
    const x0 = left + (right - left) * step / steps, x1 = left + (right - left) * (step + 1) / steps;
    const [b, d] = pair((step + 1) / steps);
    // Each adjacent patch extends beneath its neighbor to avoid antialiasing gaps in solid glyphs.
    const overlap = Math.max(.32, (x1 - x0) * .08);
    triangle(a, b, c, x0, y0, x1 - x0, y1 - y0,
      `${x0 - overlap},${y0 - overlap} ${x1 + overlap * 2},${y0 - overlap} ${x0 - overlap},${y1 + overlap * 2}`);
    triangle(d, c, b, x1, y1, x0 - x1, y0 - y1,
      `${x1 + overlap},${y1 + overlap} ${x0 - overlap * 2},${y1 + overlap} ${x1 + overlap},${y0 - overlap * 2}`);
    [a, c] = [b, d];
  }
  target.append(draw);
}

// Native SVG text hit testing includes each character cell, even a space.
// Use the local ink after textPath layout or envelope clipping. A transparent
// path adds selection for overhangs without enlarging the shape's own fill.
async function wordArtHit(vector: SVGSVGElement, output: SVGGElement, signal: AbortSignal) {
  await document.fonts.ready;
  if (!vector.isConnected || signal.aborted) return;
  const bounds = output.getBBox();
  if (!(bounds.width > 0 && bounds.height > 0)) return;
  const x = Math.floor(bounds.x) - 3, y = Math.floor(bounds.y) - 3;
  const w = Math.ceil(bounds.width) + 6, h = Math.ceil(bounds.height) + 6;
  const scale = Math.min(2, 2048 / Math.max(w, h), Math.sqrt(524288 / (w * h)));
  if (!(scale > 0)) return;
  const width = Math.ceil(w * scale), height = Math.ceil(h * scale);
  const copy = vector.ownerDocument.importNode(vector, true);
  copy.removeAttribute('style');
  copy.setAttribute('width', String(width));
  copy.setAttribute('height', String(height));
  copy.setAttribute('viewBox', [x, y, width / scale, height / scale].join(' '));
  const image = new Image();
  image.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(new XMLSerializer().serializeToString(copy));
  await image.decode();
  if (!vector.isConnected || signal.aborted) return;
  const canvas = document.createElement('canvas');
  canvas.width = width;
  canvas.height = height;
  const context = canvas.getContext('2d');
  if (!context) return;
  context.drawImage(image, 0, 0);
  const pixels = context.getImageData(0, 0, width, height).data;
  const runs: string[] = [];
  for (let row = 0; row < height; row++) {
    let start = -1;
    for (let col = 0; col <= width; col++) {
      const ink = col < width && itemAt(pixels, (row * width + col) * 4 + 3) > 0;
      if (ink && start < 0) start = col;
      if (!ink && start >= 0) {
        runs.push('M' + start + ' ' + row + 'h' + (col - start) + 'v1H' + start + 'Z');
        start = -1;
      }
    }
  }
  if (runs.length) vector.append(svg('path', { 'data-slide-word-ink': '', d: runs.join(''),
    transform: 'translate(' + x + ' ' + y + ') scale(' + (1 / scale) + ')',
    'aria-hidden': 'true', fill: 'none', stroke: 'none', 'pointer-events': 'visibleFill' }));
}

export function slideWordArt(body: Fields, layout: Fields, paragraphs: Fields[], bounds: Fields,
  familyFor: (format: Fields) => string, fallbackColor: string, resource: (id: string) => Promise<string>,
  hideFallback: () => void, editing?: AbortSignal): SVGSVGElement | undefined {
  const warp = object(layout.textWarp);
  const preset = stringValue(warp.preset);
  if (!preset || preset === 'textNoShape') return;
  const width = numeric(bounds.width) / 12_700, height = numeric(bounds.height) / 12_700;
  const drawings = drawingTextWarpPaths(preset, records(warp.adjustments).map(guide => ({
    name: stringValue(guide.name), formula: stringValue(guide.formula),
  })), width, height);
  const lines = paragraphs.filter(paragraph => Boolean(stringValue(paragraph.text).trim()));
  if (!drawings.length || !lines.length) return;
  const vector = svg('svg', { viewBox: `0 0 ${width} ${height}`, preserveAspectRatio: 'none', role: 'img',
    'aria-label': stringValue(body.text) });
  vector.classList.add('slide-word-art');
  vector.dataset.slideWordArt = preset;
  Object.assign(vector.style, { position: 'absolute', inset: '0', width: '100%', height: '100%', overflow: 'visible', pointerEvents: 'none' });
  const defs = svg('defs');
  const output = svg('g');
  vector.append(defs, output);
  const paths = drawings.map(d => {
    const path = svg('path', { d, id: 'slide-warp-' + crypto.randomUUID(), fill: 'none' });
    defs.append(path);
    return path;
  });
  const useBaseline = paths.length === 1 || preset === 'textButton';
  const groupCount = useBaseline ? paths.length : paths.length / 2;
  const sourceLines = lines.map((paragraph, index) => {
    const group = Math.min(groupCount - 1, Math.floor(index * groupCount / lines.length + (lines.length === 1 ? (groupCount - 1) / 2 : 0)));
    const glyphs = svg('text', { id: 'slide-word-glyphs-' + crypto.randomUUID(), 'xml:space': 'preserve' });
    glyphs.style.whiteSpace = 'pre';
    const path = useBaseline ? svg('textPath', { href: '#' + itemAt(paths, group).id, startOffset: '50%' }) : undefined;
    appendRuns(path ?? glyphs, paragraph, familyFor, fallbackColor, height * (useBaseline ? .55 : 1), defs, width, height, resource);
    if (path) {
      glyphs.setAttribute('text-anchor', 'middle');
      glyphs.append(path);
    }
    output.append(glyphs);
    return { group, glyphs, path };
  });
  requestAnimationFrame(() => {
    if (!vector.isConnected) return;
    for (const [index, { group, glyphs, path }] of sourceLines.entries()) {
      if (path) {
        const length = glyphs.getComputedTextLength(), available = itemAt(paths, group).getTotalLength();
        if (length > available * .96) path.setAttribute('textLength', String(available * .96));
        const siblings = sourceLines.filter(line => line.group === group);
        const position = siblings.indexOf(itemAt(sourceLines, index));
        if (position) glyphs.setAttribute('dy', String(position * Math.min(height / lines.length, 42)));
      } else {
        const rect = glyphs.getBBox();
        const siblings = sourceLines.filter(line => line.group === group);
        const band = 1 / siblings.length;
        defs.append(glyphs);
        const first = group * 2;
        warpText(output, defs, glyphs, itemAt(paths, first), itemAt(paths, first + 1), siblings.indexOf(itemAt(sourceLines, index)) * band, band, rect);
      }
    }
    if (output.childNodes.length) {
      hideFallback();
      // A failed local decode must not disable the ordinary shape and text controls.
      if (editing) void wordArtHit(vector, output, editing).catch(() => {});
    }
  });
  return vector;
}
