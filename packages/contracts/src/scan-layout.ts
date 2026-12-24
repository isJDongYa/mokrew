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
import type { ScanPdfOptions } from './document-engine.js';

export function scanPageLayout(image: { width: number; height: number }, options: ScanPdfOptions) {
  const { width, height } = image;
  const { margin, dpi, paper, orientation } = options;
  let paperWidth: number, paperHeight: number;
  if (paper === 'image') {
    paperWidth = width * 72 / dpi + 2 * margin;
    paperHeight = height * 72 / dpi + 2 * margin;
  } else {
    [paperWidth, paperHeight] = paper === 'a4' ? [595.275591, 841.889764] : [612, 792];
    if (orientation === 'landscape' || orientation === 'auto' && width > height) [paperWidth, paperHeight] = [paperHeight, paperWidth];
  }
  const ratio = Math.min((paperWidth - 2 * margin) / width, (paperHeight - 2 * margin) / height);
  const drawnWidth = width * ratio, drawnHeight = height * ratio;
  const x = (paperWidth - drawnWidth) / 2, y = (paperHeight - drawnHeight) / 2;
  return { paperWidth, paperHeight, drawnWidth, drawnHeight, x, y };
}
