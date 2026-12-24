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
type Extent = { width: number; height: number };

export function pptxAspectRatioMatches(source: Extent, next: Extent): boolean {
  // Horizontal and vertical native lines have one exact zero extent. Changing
  // the other axis preserves their aspect only while the zero stays exact.
  if (source.width === 0 && source.height > 0) return next.width === 0 && next.height > 0;
  if (source.height === 0 && source.width > 0) return next.height === 0 && next.width > 0;
  if (!(source.width > 0 && source.height > 0)) return false;
  // Native extents are integral EMUs, so a proportional resize may round one axis.
  return source.width >= source.height
    ? Math.abs(next.height - next.width * source.height / source.width) <= 1
    : Math.abs(next.width - next.height * source.width / source.height) <= 1;
}
