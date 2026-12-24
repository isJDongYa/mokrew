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
import { numeric, object, records, solidColor, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import { slideBackgroundPattern } from './slide-shape-geometry.js';

type SlideSize = Readonly<{ width: number; height: number }>;
type ResourceUrl = (id: string) => Promise<string>;

const tileAnchors: Record<string, readonly [number, number]> = {
  tl: [0, 0], t: [.5, 0], tr: [1, 0], l: [0, .5], ctr: [.5, .5], r: [1, .5], bl: [0, 1], b: [.5, 1], br: [1, 1],
};
const emuPerPixel = 9525;
const pendingBackgrounds = new WeakMap<HTMLElement, Promise<void>>();

function svgUrl(source: string): string {
  return 'data:image/svg+xml,' + encodeURIComponent(source);
}

function rectangle(value: Fields) {
  const l = numeric(value.l) / 100, t = numeric(value.t) / 100;
  return { x: l, y: t, width: 1 - l - numeric(value.r) / 100, height: 1 - t - numeric(value.b) / 100 };
}

async function imageBackground(fill: Fields, size: SlideSize, resourceUrl: ResourceUrl): Promise<string> {
  const id = stringValue(fill.resourceId);
  if (!id) return '';
  const url = placedPictureUrl(fill,size,await resourceUrl(id));
  return url ? 'url("' + url + '") 0 0 / 100% 100% no-repeat' : '';
}

export function placedPictureUrl(fill: Fields, size: SlideSize, source: string): string {
  if (!/^data:image\/[A-Za-z0-9.+-]+;base64,[A-Za-z0-9+/=]+$/u.test(source)) return '';
  const crop = rectangle(object(fill.sourceBounds));
  const target = rectangle(object(fill.stretchBounds));
  if (Math.min(crop.width, crop.height, target.width, target.height) <= 0) return '';
  const tiled = fill.mode === 'tile';
  if (!tiled && crop.x === 0 && crop.y === 0 && crop.width === 1 && crop.height === 1
      && target.x === 0 && target.y === 0 && target.width === 1 && target.height === 1) {
    return source;
  }
  const { width, height } = size;
  const tile = object(fill.tile);
  const w = tiled ? Math.max(1, (numeric(fill.width) || width) * crop.width * (numeric(tile.scaleX) || 100) / 100) : target.width * width;
  const h = tiled ? Math.max(1, (numeric(fill.height) || height) * crop.height * (numeric(tile.scaleY) || 100) / 100) : target.height * height;
  const image = `<svg width="${w}" height="${h}" viewBox="${crop.x} ${crop.y} ${crop.width} ${crop.height}" preserveAspectRatio="none"><image width="1" height="1" href="${source}" preserveAspectRatio="none"/></svg>`;
  let contents = `<g transform="translate(${target.x * width} ${target.y * height})">${image}</g>`;
  if (tiled) {
    const [anchorX, anchorY] = tileAnchors[stringValue(tile.alignment)] ?? [0, 0];
    const x = (width - w) * anchorX + numeric(tile.offsetX);
    const y = (height - h) * anchorY + numeric(tile.offsetY);
    const flip = stringValue(tile.flip);
    const flipX = flip.includes('x'), flipY = flip.includes('y');
    const horizontal = flipX ? `<use href="#tile" transform="translate(${2 * w} 0) scale(-1 1)"/>` : '';
    const vertical = flipY ? `<use href="#tile" transform="translate(0 ${2 * h}) scale(1 -1)"/>` : '';
    const both = flipX && flipY ? `<use href="#tile" transform="translate(${2 * w} ${2 * h}) scale(-1 -1)"/>` : '';
    contents = `<defs><g id="tile">${image}</g><pattern id="paint" x="${x}" y="${y}" width="${w * (flipX ? 2 : 1)}" height="${h * (flipY ? 2 : 1)}" patternUnits="userSpaceOnUse"><use href="#tile"/>${horizontal}${vertical}${both}</pattern></defs><rect width="${width}" height="${height}" fill="url(#paint)"/>`;
  }
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${width} ${height}" preserveAspectRatio="none">${contents}</svg>`;
  return svgUrl(svg);
}

function ordinaryBackground(fill: Fields, size: SlideSize): string {
  return fill.kind === 'pattern' ? slideBackgroundPattern(fill, size.width, size.height) : slidePaintCss(fill);
}

export function slidePaintCss(fill: Fields): string {
  const transparentColor = (paint: Fields): string => {
    const color = solidColor(paint);
    const opacity = Math.min(100, Math.max(0, 100 - numeric(paint.transparency)));
    return color && opacity < 100 ? `color-mix(in srgb, ${color} ${opacity}%, transparent)` : color;
  };
  if (fill.kind === 'none') return 'transparent';
  if (fill.kind === 'gradient') {
    const stops = records(fill.stops).flatMap(stop => {
      const color = transparentColor(stop);
      return color ? [`${color} ${numeric(stop.position)}%`] : [];
    });
    if (stops.length >= 2) return `linear-gradient(${numeric(fill.angle) + 90}deg, ${stops.join(', ')})`;
    return stops[0]?.replace(/\s[-.\d]+%$/u, '') ?? '';
  }
  return transparentColor(fill);
}

export function paintDrawingBackground(surface: HTMLElement, fill: Fields, size: SlideSize, resourceUrl: ResourceUrl,
  signal?: AbortSignal): Promise<void> | undefined {
  if (fill.kind === 'image') {
    const ready = imageBackground(fill, size, resourceUrl).then(async css => {
      if (!css || signal?.aborted) return;
      surface.style.background = css;
      const image = new Image();
      image.src = css.split('"')[1] ?? '';
      await image.decode();
    }).catch(() => {});
    pendingBackgrounds.set(surface, ready);
    return ready;
  }
  const css = ordinaryBackground(fill, size);
  if (css) surface.style.background = css;
  return undefined;
}

export function paintSlideBackground(surface: HTMLElement, fill: Fields, size: SlideSize, resourceUrl: ResourceUrl, signal?: AbortSignal): void {
  const ready = paintDrawingBackground(surface, fill, size, resourceUrl, signal);
  if (fill.kind === 'image') void ready?.then(() => {
    if (!signal?.aborted && surface.style.background) surface.dataset.slideBackground = stringValue(fill.mode);
  });
  if (fill.kind === 'pattern') surface.dataset.slideBackground = stringValue(fill.preset);
}

export async function waitForSlideBackgrounds(root: HTMLElement): Promise<void> {
  const surfaces = [root, ...root.querySelectorAll<HTMLElement>('.slide-surface, .slide-table-frame, .office-slide-table td')];
  await Promise.all(surfaces.map(surface => pendingBackgrounds.get(surface)));
}

export async function exportSlideBackgroundImage(fill: Fields, size: SlideSize, resourceUrl: ResourceUrl): Promise<Blob> {
  const density = Math.min(1 / emuPerPixel, 4096 / Math.max(size.width, size.height), Math.sqrt(8_000_000 / (size.width * size.height)));
  const width = Math.max(1, Math.round(size.width * density)), height = Math.max(1, Math.round(size.height * density));
  const css = fill.kind === 'image' ? await imageBackground(fill, size, resourceUrl) : ordinaryBackground(fill, size);
  if (fill.kind === 'image' && !css) throw new Error('The background picture is unavailable');
  const box = document.createElement('div');
  box.style.cssText = `width:${width}px;height:${height}px;`;
  if (css) box.style.background = css;
  const xml = new XMLSerializer().serializeToString(box);
  const image = new Image();
  image.src = svgUrl(`<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}"><foreignObject width="${width}" height="${height}">${xml}</foreignObject></svg>`);
  await image.decode();
  const canvas = document.createElement('canvas');
  canvas.width = width;
  canvas.height = height;
  const context = canvas.getContext('2d');
  if (!context) throw new Error('Background export canvas is unavailable');
  context.drawImage(image, 0, 0);
  return new Promise((resolve, reject) => canvas.toBlob(blob => blob ? resolve(blob) : reject(new Error('PNG export failed')), 'image/png'));
}
