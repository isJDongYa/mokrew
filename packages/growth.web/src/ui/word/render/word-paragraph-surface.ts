import { object, numeric, solidColor, stringValue } from '../../office-ribbon.js';
import type { Fields } from '../../office-ribbon.js';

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
    const key = paragraph.dataset.wordBorders!;
    const borders = JSON.parse(key) as Fields;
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
  const style = stroke === 'double' || stroke === 'triple' ? 'double' : /dash/u.test(stroke) ? 'dashed' : stroke === 'dotted' ? 'dotted' : 'solid';
  edge.style.setProperty('border-' + side, width(border) + 'pt ' + style + ' ' + (solidColor(border.color) || 'currentColor'));
  paragraph.append(edge);
}
