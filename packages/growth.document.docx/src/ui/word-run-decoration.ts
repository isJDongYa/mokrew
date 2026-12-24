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
import type { OfficeOption } from '@mokrew/document/ui/office-ribbon';

export const quickUnderlines: OfficeOption[] = [
  ['single',['单线','Single']],['double',['双线','Double']],['thick',['粗线','Thick']],['dotted',['点线','Dotted']],
  ['dash',['虚线','Dashed']],['dotDash',['点划线','Dot dash']],['dotDotDash',['双点划线','Dot dot dash']],['wave',['波浪线','Wave']],
];

type Underline = { style: string; color: string };

export function decorateWordRun(span: HTMLSpanElement, underline: Underline | undefined, strike: boolean, doubleStrike: boolean): void {
  if (strike || doubleStrike) {
    span.style.textDecorationLine = 'line-through';
    span.style.textDecorationStyle = doubleStrike ? 'double' : 'solid';
  }
  if (!underline) return;

  const style = underline.style.toLowerCase();
  const apply = (target: HTMLSpanElement) => {
    target.style.textDecorationLine = 'underline';
    target.style.textDecorationStyle = /wave|wavy/u.test(style) ? 'wavy'
      : /dash/u.test(style) ? 'dashed' : /dotted/u.test(style) ? 'dotted' : /double/u.test(style) ? 'double' : 'solid';
    if (/heavy|thick/u.test(style)) target.style.textDecorationThickness = '.11em';
    if (underline.color) target.style.textDecorationColor = underline.color;
  };
  if (['dotdash','dotdotdash','dashdotheavy','dashdotdotheavy'].includes(style)) {
    // CSS text-decoration offers dashes or dots but cannot alternate them.
    // Keep this on an inner span so character shading and strike stay intact.
    const line = document.createElement('span');
    const ink = underline.color || 'currentColor';
    const dots = style.includes('dotdot') ? ', '+ink+' 11px 12px, transparent 12px 14px' : '';
    line.style.backgroundImage = 'repeating-linear-gradient(to right, '+ink+' 0 6px, transparent 6px 8px, '
      +ink+' 8px 9px, transparent 9px 11px'+dots+')';
    line.style.backgroundSize = '100% '+(style.endsWith('heavy')?'max(2px, .11em)':'max(1px, .06em)');
    line.style.backgroundPosition = 'left bottom';
    line.style.backgroundRepeat = 'no-repeat';
    line.append(...span.childNodes);
    span.append(line);
  } else if (style === 'words') {
    const pieces = (span.textContent ?? '').match(/\s+|\S+/gu) ?? [];
    span.replaceChildren(...pieces.map(value => {
      if (/^\s/u.test(value)) return document.createTextNode(value);
      const word = document.createElement('span');
      word.textContent = value;
      apply(word);
      return word;
    }));
  } else if (strike || doubleStrike) {
    const inner = document.createElement('span');
    inner.append(...span.childNodes);
    apply(inner);
    span.append(inner);
  } else apply(span);
}
