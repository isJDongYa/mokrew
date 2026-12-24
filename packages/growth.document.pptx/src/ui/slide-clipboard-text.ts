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
import type { Fields } from '@mokrew/contracts/field-values';
import { officeClipboardRuns, readOfficeClipboard } from '@mokrew/document/ui/office-clipboard';

export type SlidePasteMode = 'source' | 'destination' | 'plain';
type PastedStyle = {
  fontFamily?: string; fontSize?: number; bold?: boolean; italic?: boolean; color?: string;
  underline?: string; strike?: 'sngStrike' | 'noStrike'; baseline?: number;
};
type PastedRun = PastedStyle & { text: string };
export type SlideClipboardText = { plain: string; html?: string };

export const slidePasteModes = [
  ['source', ['保留源格式', 'Keep source formatting']],
  ['destination', ['匹配目标格式', 'Match destination formatting']],
  ['plain', ['仅保留文本', 'Keep text only']],
] as const;

export function readSlideClipboardText(): Promise<SlideClipboardText> {
  return readOfficeClipboard('source');
}

export async function writeSlideClipboardText({ plain, html }: SlideClipboardText): Promise<void> {
  if (html && typeof ClipboardItem !== 'undefined' && navigator.clipboard.write) {
    await navigator.clipboard.write([new ClipboardItem({
      'text/plain': new Blob([plain], { type: 'text/plain' }),
      'text/html': new Blob([html], { type: 'text/html' }),
    })]);
  } else await navigator.clipboard.writeText(plain);
}

export function slideClipboardTextMarkup(lines: Fields[][], document: Document): string {
  const container = document.createElement('div');
  for (const runs of lines) {
    const paragraph = document.createElement('p');
    for (const run of runs) {
      if (typeof run.text !== 'string' || !run.text) continue;
      const span = document.createElement('span');
      const style = span.style;
      span.textContent = run.text;
      const family = run.resolvedFontFamily ?? run.fontFamily;
      if (typeof family === 'string') style.fontFamily = family;
      if (typeof run.fontSize === 'number') style.fontSize = run.fontSize + 'pt';
      if (typeof run.bold === 'boolean') style.fontWeight = run.bold ? 'bold' : 'normal';
      if (typeof run.italic === 'boolean') style.fontStyle = run.italic ? 'italic' : 'normal';
      if (typeof run.color === 'string') style.color = run.color;
      const decorations = [run.underline && run.underline !== 'none' ? 'underline' : '',
        run.strike && run.strike !== 'noStrike' ? 'line-through' : ''].filter(Boolean);
      if (decorations.length) style.textDecorationLine = decorations.join(' ');
      if (run.underline === 'double' || run.underline === 'dbl') style.textDecorationStyle = 'double';
      if (typeof run.baseline === 'number' && run.baseline !== 0) style.verticalAlign = run.baseline > 0 ? 'super' : 'sub';
      paragraph.append(span);
    }
    if (!paragraph.childElementCount) paragraph.append(document.createElement('br'));
    container.append(paragraph);
  }
  return container.innerHTML;
}

export function slideClipboardInsertion(data: SlideClipboardText, mode: SlidePasteMode): { value: string; paragraphs?: PastedRun[][] } {
  const plain = data.plain.replace(/\r\n?/gu, '\n');
  if (!data.html || mode === 'plain' && plain) return { value: plain };
  const formatted = officeClipboardRuns(data.html, mode === 'plain' ? 'source' : mode);
  const value = formatted.map(run => run.text).join('');
  if (!value || mode === 'plain') return { value: plain || value };
  // Keep external tables and preformatted text intact when their HTML traversal loses separators.
  const comparable = (text: string) => text.replace(/\u00a0/gu, ' ').trimEnd();
  if (plain && comparable(plain) !== comparable(value)) return { value: plain };
  const paragraphs: PastedRun[][] = [[]];
  let hasStyle = false;
  for (const { text, format = {} } of formatted) {
    const style: PastedStyle = {};
    if (typeof format.fontFamily === 'string') style.fontFamily = format.fontFamily;
    if (typeof format.fontSize === 'number') style.fontSize = format.fontSize;
    if (typeof format.bold === 'boolean') style.bold = format.bold;
    if (typeof format.italic === 'boolean') style.italic = format.italic;
    if (typeof format.color === 'string') style.color = '#' + format.color;
    if (typeof format.underlineStyle === 'string') style.underline = format.underlineStyle;
    if (typeof format.strike === 'boolean') style.strike = format.strike ? 'sngStrike' : 'noStrike';
    if (format.verticalAlign === 'superscript' || format.verticalAlign === 'subscript') {
      style.baseline = format.verticalAlign === 'superscript' ? 30 : -25;
    }
    if (Object.keys(style).length) hasStyle = true;
    for (const [index, word] of text.split('\n').entries()) {
      if (index) paragraphs.push([]);
      if (word) itemAt(paragraphs, paragraphs.length - 1).push({ ...style, text: word });
    }
  }
  return { value, ...(hasStyle ? { paragraphs } : {}) };
}
