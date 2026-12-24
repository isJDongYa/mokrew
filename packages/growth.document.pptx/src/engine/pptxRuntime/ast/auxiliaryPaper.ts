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
export type PptxPaperSize = Readonly<{ width: number; height: number }>;
export type PptxPaperBounds = PptxPaperSize & Readonly<{ x: number; y: number }>;

export type PptxAuxiliaryPaperEdit =
  | Readonly<{ kind: 'resize'; before: PptxPaperSize; size: PptxPaperSize }>
  | Readonly<{ kind: 'visibility'; partPath: string; shapeId: string; headerFooter?: string; visible: boolean }>
  | Readonly<{ kind: 'placeholder'; partPath: string; shapeId: string; type?: string; bounds?: PptxPaperBounds }>;

export function scalePaperCoordinate(value: number, axis: 'width' | 'height',
  edit: Extract<PptxAuxiliaryPaperEdit, { kind: 'resize' }>): number {
  return Math.round(value * (edit.size[axis] / edit.before[axis]));
}
