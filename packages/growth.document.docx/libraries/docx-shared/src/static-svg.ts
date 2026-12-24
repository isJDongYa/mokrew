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
// DOCX image import and reopening share a static, local-reference-only SVG subset.
export const svgNamespace = 'http://www.w3.org/2000/svg';
export const maxSvgBytes = 2 * 1024 * 1024;
const formats = new Set(['svg', 'g', 'defs', 'path', 'circle', 'ellipse', 'rect', 'line', 'polygon', 'polyline', 'title', 'desc',
  'clipPath', 'mask', 'pattern', 'symbol', 'marker', 'use', 'linearGradient', 'radialGradient', 'stop', 'text', 'tspan', 'metadata']);

export function staticSvgSource(source:string):boolean {
  return source.length <= maxSvgBytes && !/<!DOCTYPE\b|<\?(?!xml\s)|\u0000/iu.test(source)
    && !/<\?xml\s[^?]*\bencoding\s*=\s*['"](?!utf-?8['"])/iu.test(source);
}

export function staticSvgElement(ns:string|null,name:string):boolean {
  return ns===svgNamespace && formats.has(name);
}

export function staticSvgAttribute(ns:string|null,name:string,value:string):boolean {
  if (ns==='http://www.w3.org/2000/xmlns/') return true;
  if (/^on|^(?:base|src)$/iu.test(name)) return false;
  if (/^href$/iu.test(name)) return /^#[\p{L}\p{N}_.:-]+$/u.test(value.trim());
  if (/@import|javascript:|expression\s*\(|\\|\/\*|image(?:-set)?\s*\(/iu.test(value)) return false;
  return !/url\s*\(/iu.test(value.replace(/url\s*\(\s*["']?#[\p{L}\p{N}_.:-]+["']?\s*\)/giu, ''));
}
