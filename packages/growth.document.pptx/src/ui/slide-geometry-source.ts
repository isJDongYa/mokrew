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
import { choice, list, optional, shape, text, valuesOf } from '@mokrew/contracts/response-checks';
import type { DrawingGeometrySource, GeometryDefinition } from '@mokrew/document/drawing/shape-geometry-core';

const point = shape({ x: text, y: text });
const guides = list(shape({ name: text, formula: text }));
const pathCommand = shape({
  kind: text, points: list(point), arc: optional(shape({ wR: text, hR: text, stAng: text, swAng: text })),
});
const geometry = shape<GeometryDefinition>({
  adjustments: guides,
  guides,
  handles: list(shape({ kind: choice('xy', 'polar'), position: point, limits: valuesOf(text) })),
  connections: optional(list(shape({ angle: text, position: point }))),
  textRectangle: optional(shape({ l: text, t: text, r: text, b: text })),
  paths: list(shape({
    width: optional(text), height: optional(text), fill: optional(text), stroke: optional(text),
    commands: list(pathCommand),
  })),
});

// Use the editable source, never coordinates already projected onto the slide.
export const isSlideGeometrySource = shape<DrawingGeometrySource>({
  kind: text, preset: optional(text), source: optional(geometry), adjustments: guides,
});
