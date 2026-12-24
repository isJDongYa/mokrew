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
import type { Fields } from '@mokrew/contracts/field-values';
import { slidePictureResources } from './slide-picture-sources.js';

export type PictureBatchSettings = { mode: 'rotate' | 'deskew'; degrees: number }
  | { mode: 'watermark'; text: string; opacity: number }
  | { mode: 'stitch'; direction: 'horizontal' | 'vertical'; name: string }
  | { mode: 'compress'; maxDimension: number; quality: number };
export type PictureExportSettings = { local?: boolean; format: string; names: string; prefix: string; start?: number; interval?: number };

const maxItems = 16;
const rasterExtensions = /\.(?:png|jpe?g)$/iu;

export function canExportPictures(shapes: readonly Fields[]): boolean {
  return shapes.length > 0 && shapes.length <= maxItems && shapes.every(shape => shape.type === 'image'
    && Boolean(slidePictureResources(shape).resource));
}

export function canProcessPictures(shapes: readonly Fields[]): boolean {
  return canExportPictures(shapes) && shapes.every(shape => rasterExtensions.test(slidePictureResources(shape).resource));
}
