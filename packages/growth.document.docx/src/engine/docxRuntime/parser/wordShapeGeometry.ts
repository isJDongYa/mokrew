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
import { readDrawingShapeGeometry } from '@mokrew/document/drawing/shape-geometry';

export function readWordShapeGeometry(properties: Parameters<typeof readDrawingShapeGeometry>[0], width: number, height: number) {
  return width > 0 && height > 0 ? readDrawingShapeGeometry(properties, width, height) : undefined;
}
