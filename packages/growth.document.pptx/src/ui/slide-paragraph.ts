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
import { itemAt, object as obj, records as list, numeric as number, stringValue as text, solidColor as color, type Fields } from '@mokrew/contracts/field-values';
import { paintSlideTypeface, type SlideTypography } from './slide-typography.js';
import { paintSlideText } from './slide-text-paint.js';
import { paintSlideTextEffects } from './slide-text-effects.js';
import { slideRunIsProtected, sameSlideTextFormatting } from './slide-inline-text.js';

export function applySlideParagraphStyle(line: HTMLElement, paragraph: Fields, pointSize: (value: number) => string, textFit = false): void {
  const align = text(paragraph.align ?? paragraph.alignment);
  const alignment = paragraph.fontAlignment;
  if (alignment==='t'||alignment==='ctr'||alignment==='b') {
    line.style.setProperty('--slide-font-alignment',alignment==='t'?'top':alignment==='b'?'bottom':'middle');
  }
  if (['left', 'right', 'center', 'justify'].includes(align)) line.style.textAlign = align;
  if (['justify-low', 'distributed', 'thai-distributed'].includes(align)) line.style.textAlign = 'justify';
  if (align === 'distributed' || align === 'thai-distributed') line.style.textAlignLast = 'justify';
  if (paragraph.rightToLeft === true || paragraph.rightToLeft === false) line.dir = paragraph.rightToLeft ? 'rtl' : 'ltr';
  if (paragraph.eastAsianLineBreak === false) line.style.wordBreak = 'keep-all';
  else line.style.lineBreak = 'strict';
  if (paragraph.latinLineBreak === true) line.style.overflowWrap = 'anywhere';
  if (paragraph.hangingPunctuation === true) line.style.setProperty('hanging-punctuation', 'allow-end');
  const defaults = obj(paragraph.defaultRunProperties);
  const language = text(defaults.language) || list(paragraph.runs).map(run => text(run.language)).find(Boolean);
  if (language) line.lang = language;
  const lineFont = list(paragraph.runs).reduce((largest, run) => Math.max(largest, number(run.fontSize ?? defaults.fontSize)),
    0) || number(defaults.fontSize);
  if (lineFont) line.style.fontSize = pointSize(lineFont);
  const spacing = obj(paragraph.lineSpacing);
  const height = spacing.kind === 'percent' ? String(number(spacing.value) / 100)
    : spacing.kind === 'points' ? pointSize(number(spacing.value)) : '';
  if (height) line.style.lineHeight = textFit ? 'calc(' + height + ' * var(--slide-line-scale, 1))' : height;
  const before = obj(paragraph.spaceBefore);
  const after = obj(paragraph.spaceAfter);
  if (before.kind === 'points') line.style.marginBlockStart = pointSize(number(before.value));
  if (after.kind === 'points') line.style.marginBlockEnd = pointSize(number(after.value));
}

// A CSS line also contains an invisible run in the paragraph font. With
// fixed leading, different ascent metrics on that run can add extra height
// to every line and shift the anchor of the whole text body.
export function matchFixedLineFont(line: HTMLElement, paragraph: Fields): void {
  if (obj(paragraph.lineSpacing).kind !== 'points') return;
  const first = line.firstElementChild;
  const family = first instanceof HTMLElement && first.style.fontFamily;
  if (!family) return;
  for (const child of line.children) {
    if (!(child instanceof HTMLElement) || child.style.fontFamily !== family || child.hasAttribute('data-slide-font-missing')) return;
  }
  line.style.fontFamily = family;
}

export function applySlideRunStyle(segment: HTMLElement, run: Fields, defaults: Fields, pointSize: (value: number) => string,
  typography?: SlideTypography, resource?: (id: string) => Promise<string>): void {
  const authored = { ...run, ...obj(run.format), ...obj(run.style) };
  const style = { ...defaults, ...authored };
  if (typeof style.language === 'string') segment.lang = style.language;
  if (typeof style.rightToLeft === 'boolean') {
    segment.dir = style.rightToLeft ? 'rtl' : 'ltr';
    segment.style.unicodeBidi = 'isolate';
  }
  if (typeof style.bold === 'boolean') segment.style.fontWeight = style.bold ? 'bold' : 'normal';
  if (typeof style.italic === 'boolean') segment.style.fontStyle = style.italic ? 'italic' : 'normal';
  const decorations: string[] = [];
  if (style.underline && style.underline !== 'none') decorations.push('underline');
  if (style.strike === 'sngStrike' || style.strike === 'dblStrike') decorations.push('line-through');
  if (decorations.length) segment.style.textDecorationLine = decorations.join(' ');
  else if (style.underline === 'none') segment.style.textDecorationLine = 'none';
  if (style.strike === 'dblStrike' || style.underline === 'double') segment.style.textDecorationStyle = 'double';
  const font = text(authored.resolvedFontFamily ?? authored.fontFamily ?? authored.typeface ?? obj(authored.font).latin
    ?? defaults.resolvedFontFamily ?? defaults.fontFamily);
  if (font) paintSlideTypeface(segment,font,typography);
  const fontSize = number(style.fontSize ?? style.fontSizePt);
  const baseline = number(style.baseline);
  if (fontSize > 0) segment.style.fontSize = pointSize(fontSize * (baseline ? .65 : 1));
  else if (baseline) segment.style.fontSize = '.65em';
  segment.style.verticalAlign = baseline ? baseline + '%' : 'var(--slide-font-alignment, baseline)';
  if (number(style.spacing)) segment.style.letterSpacing = pointSize(number(style.spacing));
  const ink = color(style.color ?? style.fill);
  if (ink) segment.style.color = ink;
  const highlight = color(style.highlight);
  if (highlight) segment.style.backgroundColor = highlight;
  if (resource) paintSlideText(segment, style, pointSize, resource);
  paintSlideTextEffects(segment, style, pointSize);
}

export function markEditableSlideRun(segment: HTMLElement, value: string, offset: number): number {
  segment.dataset.slideTextOffset = String(offset);
  segment.dataset.slideTextLength = String(value.length);
  return offset + value.length;
}

// The draft is authoritative. Reuse a plain run only while the DOM still
// represents its previous value (native composition can replace the children).
export function updateSlideRunText(box: HTMLElement, previous: Fields[], next: Fields[]): boolean {
  if (previous.length !== 1 || next.length !== 1 || box.childNodes.length !== 1 ||
      !box.isConnected || !box.hasAttribute('data-slide-inline-editor') || box.hasAttribute('data-slide-text-composing')) return false;
  const paragraph = itemAt(previous, 0);
  const runs = list(paragraph.runs);
  if (runs.length !== 1 || list(itemAt(next, 0).runs).length !== 1 || slideRunIsProtected(itemAt(runs, 0)) ||
      list(paragraph.tabStops).length || (paragraph.bullet && obj(paragraph.bullet).kind !== 'none')) return false;
  const before = text(itemAt(runs, 0).text), after = text(itemAt(list(itemAt(next, 0).runs), 0).text);
  if (!before || !after || before === after || /[\t\r\n\v]/u.test(before) || /[\t\r\n\v]/u.test(after)) return false;
  const line = box.firstElementChild;
  const span = line?.firstElementChild;
  const node = span?.firstChild;
  if (!line?.classList.contains('slide-text-paragraph') || line.childNodes.length !== 1 ||
      !(span instanceof HTMLSpanElement) || span.dataset.slideTextOffset !== '0' || span.childNodes.length !== 1 ||
      !(node instanceof Text) || node.data !== before || !sameSlideTextFormatting(previous, next)) return false;
  node.data = after;
  span.dataset.slideTextLength = String(after.length);
  return true;
}
