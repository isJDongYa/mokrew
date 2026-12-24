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
import { numeric, object, solidColor, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import { slideBackgroundPattern } from './slide-shape-geometry.js';
import { slidePaintCss } from './slide-background.js';

// A solid glyph stroke with no authored width paints as a hairline.
// Keep this display default out of the editable line, including on recolor.
export function slideTextOutlineWidth(line: Fields, initial = 0): number {
  if (line.kind === 'none') return initial;
  if (line.width !== undefined) return numeric(line.width);
  return line.kind === 'solid' && solidColor(line.color) ? .75 : initial;
}

const pending = new WeakMap<HTMLElement, Promise<void>>();
export function paintSlideText(segment: HTMLElement, style: Fields, pointSize: (points: number) => string,
  resource: (id: string) => Promise<string>) {
  const paint = object(style.textPaint);
  const outline = object(style.textOutline);
  const stroke = slidePaintCss(outline);
  const width = slideTextOutlineWidth(outline);
  if (stroke && width > 0) {
    segment.style.setProperty('-webkit-text-stroke', pointSize(width) + ' ' + stroke);
    segment.style.setProperty('paint-order', 'stroke fill');
  }
  if (paint.kind === 'none' || paint.kind === 'solid') {
    const ink = slidePaintCss(paint);
    if (ink) segment.style.color = ink;
    return;
  }
  if (!['gradient', 'pattern', 'image'].includes(stringValue(paint.kind))) return;
  const text = document.createElement('span');
  text.dataset.slideGlyphFill = stringValue(paint.kind);
  text.replaceChildren(...segment.childNodes);
  segment.append(text);
  const apply = (background: string) => {
    if (!background) return;
    text.style.background = background;
    text.style.backgroundClip = 'text';
    text.style.color = 'transparent';
    text.style.setProperty('box-decoration-break', 'clone');
  };
  if (paint.kind === 'gradient') apply(slidePaintCss(paint));
  else if (paint.kind === 'pattern') {
    const ready = new Promise<void>(resolve => requestAnimationFrame(() => {
      const { width, height } = text.getBoundingClientRect();
      const emus = (pixels: number) => Math.max(1, pixels) * 9525;
      apply(slideBackgroundPattern(paint, emus(width), emus(height)));
      resolve();
    }));
    pending.set(text, ready);
  } else if (typeof paint.resourceId === 'string') {
    const ready = resource(paint.resourceId).then(async url => {
      if (!/^data:image\/[\w.+-]+;base64,[A-Za-z0-9+/=]+$/u.test(url)) return;
      const image = new Image();
      image.src = url;
      await image.decode();
      const tiled = paint.mode === 'tile';
      const size = tiled && image.naturalWidth && image.naturalHeight
        ? `${pointSize(image.naturalWidth * .75)} ${pointSize(image.naturalHeight * .75)}` : '100% 100%';
      apply(`url("${url}") 0 0 / ${size} ${tiled ? 'repeat' : 'no-repeat'}`);
    }).catch(() => {});
    pending.set(text, ready);
  }
}

export async function waitForSlideTextPaint(root: HTMLElement) {
  await Promise.all(Array.from(root.querySelectorAll<HTMLElement>('[data-slide-glyph-fill]'), item => pending.get(item)));
}
