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
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/index';

const universalPoints = new Map([
  ['mm', 72 / 25.4], ['cm', 72 / 2.54], ['in', 72], ['pt', 1], ['pc', 12], ['pi', 12],
]);
const xmlSpace = (value: string | undefined): string => value?.replace(/^[ \t\r\n]+|[ \t\r\n]+$/gu, '') ?? '';

export function wordBoolean(value: string | undefined, namespace: string | undefined): boolean | undefined {
  const lexical = xmlSpace(value);
  if (lexical === '1' || lexical === 'true') return true;
  if (lexical === '0' || lexical === 'false') return false;
  if (namespace === OOXML_NAMESPACE.wordprocessingml) {
    if (value === 'on') return true;
    if (value === 'off') return false;
  }
  return undefined;
}

export function wordDecimal(value: string | undefined): number | undefined {
  const lexical = xmlSpace(value);
  if (!/^[+-]?[0-9]+$/u.test(lexical)) return undefined;
  const number = Number(lexical);
  return Number.isSafeInteger(number) ? number : undefined;
}

export function wordMeasure(value: string | undefined, unitsPerPoint: number, options: { signed: boolean; allowInteger?: boolean }): number | undefined {
  const integer = options.allowInteger === false ? undefined : wordDecimal(value);
  if (integer !== undefined) return !options.signed && integer < 0 ? undefined : integer / unitsPerPoint;
  const match = /^(-?[0-9]+(?:\.[0-9]+)?)(mm|cm|in|pt|pc|pi)$/u.exec(xmlSpace(value));
  if (!match?.[1] || !match[2] || !options.signed && match[1].startsWith('-')) return undefined;
  const scale = universalPoints.get(match[2]);
  if (scale === undefined) return undefined;
  const points = Number(match[1]) * scale;
  return Number.isFinite(points) && Math.abs(points) <= Number.MAX_SAFE_INTEGER ? points : undefined;
}

export function wordTablePercentage(value: string | undefined, namespace: string): number | undefined {
  const lexical = xmlSpace(value);
  if (/^-?[0-9]+(?:\.[0-9]+)?%$/u.test(lexical)) {
    const number = Number(lexical.slice(0, -1));
    return Number.isFinite(number) && Math.abs(number) <= Number.MAX_SAFE_INTEGER ? number : undefined;
  }
  const steps = namespace === OOXML_NAMESPACE.wordprocessingml ? wordDecimal(value) : undefined;
  return steps === undefined ? undefined : steps / 50;
}

export function wordHex(value: string | undefined, bytes: number): string | undefined {
  const lexical = xmlSpace(value);
  return lexical.length === 2 * bytes && /^[0-9a-f]+$/iu.test(lexical) ? lexical : undefined;
}

export function wordTextScale(value: string | undefined, namespace: string | undefined): number | undefined {
  const lexical = xmlSpace(value);
  const number = /^[0-9]+%$/u.test(lexical) ? wordDecimal(lexical.slice(0, -1))
    : namespace === OOXML_NAMESPACE.wordprocessingml ? wordDecimal(value) : undefined;
  return number !== undefined && number >= 0 && number <= 600 ? number : undefined;
}
