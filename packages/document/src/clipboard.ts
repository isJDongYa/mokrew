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
import { itemAt } from '@mokrew/contracts/field-values';
type Fields = Record<string, unknown>;

export type ClipboardRun = { text: string; symbol?:{codePoint:number; fontFamily:string; extended?:boolean}; href?: string; format?: Fields; named?: { name: string; format: Fields; direct?: Fields }; styleId?: string; paragraphBreak?: boolean };
const clipboardStyle = ['fontFamily', 'asciiFont', 'eastAsiaFont', 'complexScriptFont', 'fontSize', 'complexScriptFontSize',
  'color', 'bold', 'italic', 'underlineStyle', 'strike',
  'verticalAlign', 'characterSpacing'] as const;

export function allowedFormat(format: Fields): Fields {
  const clean: Fields = {};
  for (const key of clipboardStyle) {
    const value = format[key];
    if (key === 'bold' || key === 'italic' || key === 'strike') {
      if (typeof value === 'boolean') clean[key] = value;
    } else if (key === 'fontFamily' || key === 'asciiFont' || key === 'eastAsiaFont' || key === 'complexScriptFont') {
      if (typeof value === 'string' && value.trim() && value.length <= 255 && !/[\u0000-\u001f]/u.test(value)) clean[key] = value.trim();
    } else if (key === 'fontSize' || key === 'complexScriptFontSize' || key === 'characterSpacing') {
      const bounds = key === 'characterSpacing' ? [-1584,1584] : [1,1638];
      if (typeof value === 'number' && value >= itemAt(bounds, 0) && value <= itemAt(bounds, 1)) clean[key] = value;
    } else if (key === 'color') {
      if (typeof value === 'string' && /^#?[\da-f]{6}$/iu.test(value)) clean[key] = value.replace(/^#/u,'').toUpperCase();
    } else if (key === 'underlineStyle') {
      if (typeof value === 'string' && ['none', 'single', 'double', 'dotted', 'dash', 'wave'].includes(value)) clean[key] = value;
    } else if (['baseline','superscript','subscript'].includes(String(value))) clean[key] = value;
  }
  return clean;
}

// Preserve ordinary links without resolving clipboard-relative addresses against the editor.
export function clipboardHref(value: string | null): string | undefined {
  const href = value?.trim();
  if (!href || href.length > 8192) return;
  if (/^#[\p{L}\p{N}_][\p{L}\p{N}_.:-]*$/u.test(href)) return href;
  if (URL.canParse(href) && ['http:', 'https:', 'mailto:'].includes(new URL(href).protocol)) return href;
  return undefined;
}
