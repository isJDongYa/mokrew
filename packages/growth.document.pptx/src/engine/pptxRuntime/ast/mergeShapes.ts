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
import type { GeometryDefinition } from '@mokrew/document/drawing/shape-geometry';

export type PptxShapeMergeOperation = 'union' | 'intersect' | 'subtract' | 'combine' | 'fragment';
export type PptxShapeMergeCommand = Readonly<{
  kind: 'presentation.mergeShapes';
  slideId: string;
  shapeIds: readonly string[];
  operation: PptxShapeMergeOperation;
}>;
export type PptxShapeMergeBounds = Readonly<{ x: number; y: number; width: number; height: number }>;
export type PptxShapeMergeWrite = Readonly<{
  kind: 'mergeShapeGeometry';
  slideId: string;
  shapeId: string;
  sourceIds: readonly string[];
  bounds: PptxShapeMergeBounds;
  geometry: GeometryDefinition;
}>;
