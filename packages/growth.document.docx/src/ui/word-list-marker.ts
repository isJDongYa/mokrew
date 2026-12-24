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
import { element } from '@mokrew/workbench/ui/elements';
import { object, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import { officeFontFamily } from '@mokrew/document/ui/office-typography';
import { wordSymbolGlyph } from './word-typography.js';
import type { OfficeTypography } from '@mokrew/document/ui/office-typography';
import { wordSourceOffset } from './word/render/word-paragraph-flow.js';

export type WordListRange = { startParagraphId: string; endParagraphId: string };

export function selectedWordListRange(root: HTMLElement, range: Range, first: HTMLElement, last: HTMLElement): WordListRange | undefined {
  const startParagraphId = first.dataset.paragraph;
  const preceding = wordSourceOffset(last, { node: range.endContainer, offset: range.endOffset }) === 0
    ? Array.from(root.querySelectorAll<HTMLElement>('[data-paragraph]')).findLast(node => node !== last && range.intersectsNode(node))
    : last;
  const endParagraphId = preceding?.dataset.paragraph;
  return startParagraphId && endParagraphId ? { startParagraphId, endParagraphId } : undefined;
}

export function renderWordListMarker(block: Fields, style: Fields, typography: OfficeTypography | undefined, makePicture: (id: string) => HTMLImageElement): HTMLElement | undefined {
  const marker = object(block.listMarker);
  const definition = object(block.numberingDefinition);
  const resource = stringValue(marker.resourceId);
  const value = stringValue(marker.text);
  if (!resource && !value) return;
  const span = element('span', 'word-list-marker');
  span.setAttribute('aria-hidden', 'true');
  span.contentEditable = 'false';
  span.dataset.wordInlineLength = '0';
  span.dataset.wordListLevel = String(block.numberingLevel ?? 0);
  span.style.display = 'inline-block';
  span.style.whiteSpace = 'nowrap';
  span.style.userSelect = 'none';
  span.style.textIndent = '0';
  span.style.textAlign = definition.alignment === 'right' ? 'end' : definition.alignment === 'center' ? 'center' : 'start';
  if (definition.suffix === 'tab' && typeof style.hangingIndent === 'number' && style.hangingIndent > 0) {
    span.style.minInlineSize = style.hangingIndent + 'pt';
    span.style.paddingInlineEnd = '.18em';
    span.style.boxSizing = 'border-box';
  } else if (definition.suffix !== 'nothing') span.style.marginInlineEnd = '.25em';
  const appearance = object(marker.textStyle);
  const family = /[\u3000-\u9fff\uff00-\uffef]/u.test(value) ? appearance.eastAsiaFont ?? appearance.fontFamily : appearance.fontFamily;
  if (typeof family === 'string') span.style.fontFamily = officeFontFamily(family, typography);
  if (typeof appearance.color === 'string') span.style.color = appearance.color;
  if (typeof appearance.fontSize === 'number') span.style.fontSize = appearance.fontSize + 'pt';
  if (appearance.bold === true) span.style.fontWeight = 'bold';
  if (appearance.italic === true) span.style.fontStyle = 'italic';
  if (resource) {
    const count = Math.min(32, Math.max(1, Number(marker.repetitions) || 1));
    for (let index = 0; index < count; index++) {
      const image = makePicture(resource);
      image.alt = '';
      image.draggable = false;
      image.style.height = typeof marker.height === 'number' ? marker.height + 'pt' : '1em';
      image.style.width = typeof marker.width === 'number' ? marker.width + 'pt' : 'auto';
      image.style.verticalAlign = 'text-bottom';
      span.append(image);
    }
  } else {
    span.dataset.listMarker = value.replace(/[\uf020-\uf0ff]/gu,
      char => wordSymbolGlyph(family, char.codePointAt(0)) ?? char);
  }
  return span;
}
