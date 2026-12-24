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
import { object, numeric, solidColor, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';

const sides = ['top', 'left', 'bottom', 'right'] as const;
const visible = (border: Fields) => typeof border.style === 'string' && border.style !== 'nil' && border.style !== 'none';
const width = (border: Fields) => numeric(border.size) || .5;

export function prepareWordParagraphSurface(paragraph: HTMLElement, format: Fields): void {
  const borders = object(format.borders);
  if (Object.keys(borders).length) {
    paragraph.dataset.wordBorders = JSON.stringify(borders);
    paragraph.style.position = 'relative';
    for (const side of sides) {
      const border = object(borders[side]);
      if (visible(border)) paragraph.style.setProperty('padding-' + side, width(border) + numeric(border.space) + 'pt');
    }
  }
  paintWordShading(paragraph, object(format.shading));
}

export function paintWordShading(paragraph: HTMLElement, shade: Fields): void {
  const pattern = stringValue(shade.pattern);
  if (pattern === 'nil') return;
  const fill = solidColor(shade.fill);
  const ink = solidColor(shade.color) || '#292929';
  if (pattern === 'solid') { paragraph.style.backgroundColor = ink; return }
  if (fill) paragraph.style.backgroundColor = fill;
  const percentage = /^pct(\d{1,2})$/u.exec(pattern);
  if (percentage) {
    const density = Math.max(0, Math.min(100, Number(percentage[1])));
    const radius = Math.round(200 * Math.sqrt(density / Math.PI)) / 10;
    paragraph.style.backgroundImage = `radial-gradient(circle closest-side, ${ink} ${radius}%, transparent ${radius}%)`;
    paragraph.style.backgroundSize = '5px 5px';
  } else if (/stripe|cross/iu.test(pattern)) {
    const thickness = pattern.startsWith('thin') ? '.75px' : '1.5px';
    const stripes = (angle: number) => `repeating-linear-gradient(${angle}deg, ${ink} 0 ${thickness}, transparent ${thickness} 6px)`;
    const angle = /reverse/iu.test(pattern) ? -45 : /diag/iu.test(pattern) ? 45 : /vert/iu.test(pattern) ? 90 : 0;
    paragraph.style.backgroundImage = /cross/iu.test(pattern) ? `${stripes(angle)}, ${stripes(angle + 90)}` : stripes(angle);
  }
}

export function paintWordParagraphBorders(root: HTMLElement): void {
  for (const paragraph of root.querySelectorAll<HTMLElement>('p[data-word-borders]')) {
    const key = paragraph.dataset.wordBorders;
    const parsed: unknown = JSON.parse(key ?? '');
    const borders = object(parsed);
    const same = (neighbor: Element | null) => neighbor instanceof HTMLElement && neighbor.dataset.wordBorders === key;
    for (const side of sides) {
      if (side === 'top' && same(paragraph.previousElementSibling)) continue;
      const between = side === 'bottom' && same(paragraph.nextElementSibling);
      const border = object(between ? borders.between : borders[side]);
      if (visible(border)) drawEdge(paragraph, side, border, between ? 'between' : side);
    }
    const bar = object(borders.bar);
    if (visible(bar)) drawEdge(paragraph, paragraph.dir === 'rtl' ? 'right' : 'left', bar, 'bar');
  }
}

function drawEdge(paragraph: HTMLElement, side: typeof sides[number], border: Fields, name: string): void {
  const edge = document.createElement('span');
  edge.dataset.wordBorderEdge = name;
  edge.setAttribute('aria-hidden', 'true');
  Object.assign(edge.style, { position: 'absolute', pointerEvents: 'none', [side]: '0' });
  const horizontal = side === 'top' || side === 'bottom';
  edge.style.setProperty(horizontal ? 'inset-inline' : 'inset-block', '0');
  const stroke = stringValue(border.style).toLowerCase();
  if (horizontal && paragraph.closest('.word-page-story') && drawStoryRule(edge,stroke,border)) {
    paragraph.append(edge);
    return;
  }
  const style = stroke === 'double' || stroke === 'triple' ? 'double' : /dash/u.test(stroke) ? 'dashed' : stroke === 'dotted' ? 'dotted' : 'solid';
  edge.style.setProperty('border-' + side, width(border) + 'pt ' + style + ' ' + (solidColor(border.color) || 'currentColor'));
  paragraph.append(edge);
}

// Keep decorative rules inside the header/footer's reserved paragraph border
// area. Empty spans cannot leak extra characters into a selection or a field.
function drawStoryRule(edge:HTMLElement,stroke:string,border:Fields):boolean {
  const fill = solidColor(border.color) || 'currentColor';
  const size = width(border);
  const bands:Record<string,string> = {
    triple:'currentColor 0 20%,transparent 20% 40%,currentColor 40% 60%,transparent 60% 80%,currentColor 80% 100%',
    thickthinmediumgap:'currentColor 0 50%,transparent 50% 75%,currentColor 75% 100%',
    thinthickmediumgap:'currentColor 0 25%,transparent 25% 50%,currentColor 50% 100%',
    threedemboss:'color-mix(in srgb,currentColor 65%,black) 0 35%,currentColor 35% 60%,color-mix(in srgb,currentColor 25%,white) 60% 100%',
  };
  if (Object.hasOwn(bands,stroke)) edge.style.backgroundImage='linear-gradient(to bottom,'+bands[stroke]+')';
  else if (stroke==='dotdash') edge.style.backgroundImage='repeating-linear-gradient(to right,currentColor 0 5pt,transparent 5pt 7pt,currentColor 7pt 8pt,transparent 8pt 10pt)';
  else if (stroke==='dashdotstroked') edge.style.backgroundImage='repeating-linear-gradient(120deg,currentColor 0 1.5pt,transparent 1.5pt 3pt)';
  else if (stroke==='wave'||stroke==='doublewave') {
    const lines=stroke==='wave'?['M0 3 Q3 -1 6 3 T12 3']:['M0 2 Q3 -1 6 2 T12 2','M0 6 Q3 3 6 6 T12 6'];
    const path='<svg xmlns="http://www.w3.org/2000/svg" width="12" height="8" viewBox="0 0 12 8" preserveAspectRatio="none"><path fill="none" stroke="black" stroke-width="1.5" d="'+lines.join(' ')+'"/></svg>';
    edge.style.maskImage='url("data:image/svg+xml,'+encodeURIComponent(path)+'")';
    edge.style.maskSize='7pt 100%';
    edge.style.backgroundColor='currentColor';
  } else return false;
  edge.dataset.wordStoryRule=stroke;
  edge.style.color=fill;
  edge.style.height=size+'pt';
  edge.style.printColorAdjust='exact';
  return true;
}
