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
import { object, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';

import { rasterizeOfficeSvg } from '@mokrew/document/ui/office-svg-file';

export function slidePictureResources(shape: Fields) {
  const sources = object(shape.pictureSources);
  const vector = stringValue(object(sources.vector).resourceId);
  const embedded = stringValue(shape.resourceId);
  return {
    resource: vector || embedded,
    fallback: vector && embedded && vector !== embedded ? embedded : undefined,
    linked: stringValue(object(sources.vectorLink ?? sources.link).target),
  };
}

export async function slideSvgFile(base64: string): Promise<{ mimeType: string; dataBase64: string; svgBase64: string }> {
  const raster = await rasterizeOfficeSvg(base64);
  return { mimeType: 'image/png', dataBase64: raster.pngBase64, svgBase64: base64 };
}
