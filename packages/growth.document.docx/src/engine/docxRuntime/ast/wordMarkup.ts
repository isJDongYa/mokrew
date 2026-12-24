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
import { SUPPORTED_DOCX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { cacheNamespace } from '../fieldCache.js';
import { chartExNamespace } from '../wordChartDrawing.js';

const animation = 'http://schemas.microsoft.com/office/drawing/2018/animation';
export const modelNamespaces = ['http://schemas.microsoft.com/office/drawing/2017/model3d',
  animation, animation+'/model3d'] as const;

export function wordPartNamespaces(extra:readonly string[] = []) {
  return new Set([...SUPPORTED_DOCX_NAMESPACES,cacheNamespace,chartExNamespace,...modelNamespaces,...extra]);
}
