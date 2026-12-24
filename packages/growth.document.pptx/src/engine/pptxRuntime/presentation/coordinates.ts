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
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';

const emuPerUnit: Readonly<Record<string, number>> = { mm: 36_000, cm: 360_000, in: 914_400, pt: 12_700, pc: 152_400, pi: 152_400 } as const;

export function parsePptxUniversalMeasure(value: string | undefined): number | undefined {
  const match = /^(-?[0-9]+(?:\.[0-9]+)?)(mm|cm|in|pt|pc|pi)$/u.exec(value ?? '');
  if (!match) return undefined;
  const number = Number(match[1]) * (emuPerUnit[match[2] ?? ''] ?? NaN);
  return Number.isFinite(number) && Math.abs(number) <= Number.MAX_SAFE_INTEGER ? number : undefined;
}

export function parsePptxCoordinate(value: string | undefined): number | undefined {
  const text = value?.trim();
  if (text === undefined) return undefined;
  if (!/^[+-]?[0-9]+$/u.test(text)) return parsePptxUniversalMeasure(text);
  const number = Number(text);
  return Number.isSafeInteger(number) ? number : undefined;
}

// Strict ST_Percentage uses a percent sign. Transitional also permits
// thousandths of a percent, the native unit of stored crop rectangles.
export function pptxCropPercentage(value: number, drawingNamespace: string): string {
  const units = Math.round(value * 1000);
  return drawingNamespace === OOXML_NAMESPACE.strictDrawingml ? units / 1000 + '%' : String(units);
}
