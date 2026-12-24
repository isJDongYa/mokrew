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
export const PPTX_PICTURE_MAXIMUM_AXIS = 4096;

/** Lay out a single PNG in source pixels, preserving selection order. */
export function pictureStitchPlan(images: readonly { width: number; height: number }[], horizontal: boolean) {
  if (images.length < 2 || images.length > PPTX_PICTURE_MAXIMUM_AXIS || images.some(image =>
    !Number.isFinite(image.width) || !Number.isFinite(image.height) || image.width <= 0 || image.height <= 0)) {
    throw new RangeError('Invalid dimensions for stitching pictures');
  }
  const common = Math.min(...images.map(image => horizontal ? image.height : image.width));
  const lengths = images.map(image => common * (horizontal ? image.width / image.height : image.height / image.width));
  const total = lengths.reduce((sum, length) => sum + length, 0);
  const maxAxis = PPTX_PICTURE_MAXIMUM_AXIS;
  const scale = Math.min(1, (maxAxis - images.length) / total, maxAxis / common);
  const widths = lengths.map(length => Math.max(1, Math.floor(length * scale)));
  const length = widths.reduce((sum, value) => sum + value, 0);
  const across = Math.max(1, Math.floor(common * scale));
  let offset = 0;
  const boxes = widths.map(span => {
    const start = offset;
    offset += span;
    return horizontal ? { x: start, y: 0, width: span, height: across } : { x: 0, y: start, width: across, height: span };
  });
  return { width: horizontal ? length : across, height: horizontal ? across : length, boxes };
}

export type PictureStamp = {
  x: number; y: number; size: number; angle: number; opacity: number;
  tile: boolean; gap: number; color: string; font: string; text: string;
};

type Paint<Image> = {
  save(): void; restore(): void; translate(x: number, y: number): void; rotate(angle: number): void;
  drawImage(image: Image, x: number, y: number, width: number, height: number): void;
  fillText(text: string, x: number, y: number, maxWidth: number): void;
  measureText(text: string): { width: number };
  font: string; fillStyle: unknown; globalAlpha: number; textBaseline: string;
};

// Sizes and gaps are relative to the short edge. Anchors use the rotated bounding box.
export function stampPicture<Image extends { width: number; height: number }>(
  context: Paint<Image>, width: number, height: number, stamp: PictureStamp, image?: Image,
) {
  const unit = Math.min(width, height) / 100;
  const angle = stamp.angle * Math.PI / 180;
  const sin = Math.abs(Math.sin(angle)), cos = Math.abs(Math.cos(angle));
  context.save();
  try {
    context.font = (unit * stamp.size) + 'px "' + stamp.font + '", sans-serif';
    const h = unit * stamp.size;
    const w = image ? h * image.width / image.height : context.measureText(stamp.text).width;
    const boxW = cos * w + sin * h, boxH = cos * h + sin * w;
    const fit = Math.min(1, width / boxW, height / boxH);
    const dx = boxW * fit + unit * stamp.gap, dy = boxH * fit + unit * stamp.gap;
    const cx = boxW * fit / 2 + (width - boxW * fit) * stamp.x / 100;
    const cy = boxH * fit / 2 + (height - boxH * fit) * stamp.y / 100;
    if (!(w > 0 && h > 0) || stamp.tile && (width/dx+2) * (height/dy+2) > 4096) {
      throw new RangeError('Increase picture stamp size or spacing');
    }
    context.font = (h * fit) + 'px "' + stamp.font + '", sans-serif';
    context.textBaseline = 'middle';
    context.fillStyle = stamp.color;
    context.globalAlpha = stamp.opacity / 100;
    const firstX = stamp.tile ? cx - Math.ceil(cx / dx) * dx : cx;
    const firstY = stamp.tile ? cy - Math.ceil(cy / dy) * dy : cy;
    for (let y = firstY; y <= height + dy / 2; y += dy) {
      for (let x = firstX; x <= width + dx / 2; x += dx) {
        context.save();
        context.translate(x, y);
        context.rotate(angle);
        if (image) context.drawImage(image, -w*fit/2, -h*fit/2, w*fit, h*fit);
        else context.fillText(stamp.text, -w*fit/2, 0, w*fit);
        context.restore();
        if (!stamp.tile) break;
      }
      if (!stamp.tile) break;
    }
  } finally { context.restore() }
}

type Extent = { width: number; height: number };
type Photo = { bounds: Extent; rotation?: number };
/** Fit the actual oriented rectangle in each cell. Keep the individual pictures editable. */
export function pictureLayout(page: Extent, pictures: readonly Photo[], columns: number, gapPercent: number) {
  const count = pictures.length;
  if (count < 2 || count > 16 || !Number.isInteger(columns) || columns < 1 || columns > count
    || !Number.isFinite(gapPercent) || gapPercent < 0 || gapPercent > 10) throw new RangeError('Invalid picture layout');
  const rows = Math.ceil(count / columns);
  const gap = gapPercent * Math.min(page.width, page.height) / 100;
  const width = (page.width - gap * (columns + 1)) / columns;
  const height = (page.height - gap * (rows + 1)) / rows;
  if (!(width >= 1 && height >= 1)) throw new RangeError('Reduce the space between pictures');
  return pictures.map(({ bounds, rotation }, i) => {
    const radians = (rotation ?? 0) * Math.PI / 180;
    const c = Math.abs(Math.cos(radians)), s = Math.abs(Math.sin(radians));
    const scale = Math.min(width / (bounds.width * c + bounds.height * s), height / (bounds.height * c + bounds.width * s));
    if (!(bounds.width > 0 && bounds.height > 0 && Number.isFinite(scale))) throw new RangeError('Invalid source size');
    const row = Math.floor(i / columns);
    const inRow = Math.min(count - row*columns, columns);
    const left = gap + (i % columns + (columns - inRow)/2) * (width + gap);
    const top = gap + row * (height + gap);
    const w = Math.max(1, Math.round(bounds.width * scale));
    const h = Math.max(1, Math.round(bounds.height * scale));
    return { x: Math.round(left + (width - w)/2), y: Math.round(top + (height - h)/2), width: w, height: h };
  });
}

export { pictureCarousel, pictureCarouselSpeeds, pictureCarouselStyles } from './pptx-picture-carousel.js';
export type { PictureCarouselOptions } from './pptx-picture-carousel.js';
