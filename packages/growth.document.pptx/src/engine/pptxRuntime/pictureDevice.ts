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
import { createRequire } from 'node:module';

type Device = Pick<typeof import('@napi-rs/canvas'), 'Image' | 'Path2D' | 'PathOp' | 'createCanvas' | 'GlobalFonts'>;

function supportsPictureOperations(value: unknown): value is Device {
  if (!value || typeof value !== 'object' || !('Image' in value) || typeof value.Image !== 'function'
    || !('createCanvas' in value) || typeof value.createCanvas !== 'function'
    || !('Path2D' in value) || typeof value.Path2D !== 'function'
    || !('PathOp' in value) || !('GlobalFonts' in value)) return false;
  const { PathOp, GlobalFonts } = value;
  return !!PathOp && typeof PathOp === 'object' && 'Union' in PathOp && 'Difference' in PathOp && 'Intersect' in PathOp && 'Xor' in PathOp
    && !!GlobalFonts && typeof GlobalFonts === 'object' && 'has' in GlobalFonts && typeof GlobalFonts.has === 'function'
    && 'register' in GlobalFonts && typeof GlobalFonts.register === 'function'
    && 'removeBatch' in GlobalFonts && typeof GlobalFonts.removeBatch === 'function';
}

// Keep native rasterization out of the parsing and text-only paths.
let loaded: Device | undefined;
export function pictureDevice(): Device {
  if (loaded) return loaded;
  const canvas: unknown = createRequire(import.meta.url)('@napi-rs/canvas');
  if (!supportsPictureOperations(canvas)) throw new Error('PPTX picture renderer is unavailable');
  return loaded = canvas;
}
