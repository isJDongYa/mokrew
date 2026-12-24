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
import { numeric, object, solidColor, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import { officeFontFamily } from '@mokrew/document/ui/office-typography';

function position(axis: Fields, leading: string, trailing: string): [string,number] {
  const margin = axis.relative === 'margin' || axis.relative === 'text';
  const start = margin ? 'var(--page-' + leading + ', 0px)' : '0px';
  const end = margin ? 'var(--page-' + trailing + ', 0px)' : '0px';
  if (axis.align === 'center') return ['calc((100% + ' + start + ' - ' + end + ') / 2)',-50];
  if ([trailing,'outside'].includes(stringValue(axis.align))) return ['calc(100% - ' + end + ')',-100];
  return ['calc(' + start + ' + ' + numeric(axis.offset) + 'pt)',0];
}

export function renderWordWatermark(mark: Fields, picture: (id: string) => HTMLImageElement): HTMLElement | undefined {
  const source = stringValue(mark.resourceId);
  const label = stringValue(mark.text);
  if (!source && !label) return;
  const layer = element('span','word-page-watermark');
  layer.dataset.wordWatermark = source ? 'picture' : 'text';
  layer.setAttribute('aria-hidden','true');
  const [left,x] = position(object(mark.x),'left','right');
  const [top,y] = position(object(mark.y),'top','bottom');
  Object.assign(layer.style, {
    left, top, width:numeric(mark.width) + 'pt', height:numeric(mark.height) + 'pt',
    opacity:String(typeof mark.opacity === 'number' ? mark.opacity : .2),
    zIndex:mark.behind === false ? '2' : '-1',
    transform:'translate('+x+'%, '+y+'%) rotate('+numeric(mark.rotation)+'deg)',
  });
  if (source) {
    const image = picture(source);
    image.alt = '';
    if (mark.washout) image.style.filter='contrast(30%) brightness(150%)';
    layer.append(image);
  } else {
    const value = element('span','word-watermark-text',label);
    value.style.color = solidColor(mark.color) || '#526578';
    value.style.fontFamily = officeFontFamily(stringValue(mark.font) || 'Arial');
    if (mark.bold === true) value.style.fontWeight = 'bold';
    const size = numeric(mark.fontSize);
    value.style.fontSize = (size >= 5 ? size : Math.min(80,Math.max(14,numeric(mark.width)*1.5/label.length))) + 'pt';
    layer.append(value);
  }
  return layer;
}
