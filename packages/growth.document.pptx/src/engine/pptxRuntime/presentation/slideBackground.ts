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
import { isObject, isList } from '@mokrew/contracts/field-values';
import { percentageNumber, validateColor } from './editorXmlSupport.js';

type Paint = Readonly<{ color: string; transparency?: number; scheme?: string }>;
type ColorStop = Paint & Readonly<{ position: number }>;
type Fill = (Paint & Readonly<{ kind: 'solid' }>) | Readonly<{
  kind: 'gradient'; angle: number; stops: readonly ColorStop[]; rotateWithShape: true; scaled: true;
}> | Readonly<{ kind: 'pattern'; preset: string; foreground: Paint; background: Paint }>;

export function normalizeSlideBackground(value: unknown): Fill {
  const paint = record(value);
  if (paint.kind === 'gradient') {
    if (typeof paint.angle !== 'number' || !Number.isFinite(paint.angle)) throw new TypeError('PPTX background angle must be finite');
    const angle = Math.round((((paint.angle % 360) + 360) % 360) * 60_000) % 21_600_000 / 60_000;
    if (!isList(paint.stops) || paint.stops.length < 2 || paint.stops.length > 64) {
      throw new RangeError('PPTX background requires between 2 and 64 gradient stops');
    }
    const stops = paint.stops.map(item => {
      const stop = record(item);
      return Object.freeze({ position: portion(stop.position), ...color(stop) });
    }).sort((left, right) => left.position - right.position);
    return Object.freeze({ kind: 'gradient', angle, stops: Object.freeze(stops), rotateWithShape: true, scaled: true });
  }
  if (paint.kind === 'pattern') {
    if (typeof paint.preset !== 'string' || !/^[A-Za-z0-9]{1,32}$/u.test(paint.preset)) throw new TypeError('Invalid PPTX background pattern');
    return Object.freeze({ kind: 'pattern', preset: paint.preset, foreground: color(record(paint.foreground)), background: color(record(paint.background)) });
  }
  if (paint.kind !== undefined && paint.kind !== 'solid') throw new TypeError('Unsupported PPTX slide background fill');
  return Object.freeze({ kind: 'solid', ...color(paint), ...(typeof paint.scheme === 'string' ? { scheme: paint.scheme } : {}) });
}

function record(value: unknown): Record<string, unknown> {
  if (!isObject(value)) {
    throw new TypeError('PPTX slide background must be an object');
  }
  return value;
}

function color(value: Record<string, unknown>): Paint {
  return {
    color: validateColor(typeof value.color === 'string' ? value.color : undefined),
    ...(value.transparency === undefined ? {} : { transparency: portion(value.transparency) }),
  };
}

function portion(value: unknown): number {
  return Math.round(percentageNumber(value, 'background percentage') * 1_000) / 1_000;
}
