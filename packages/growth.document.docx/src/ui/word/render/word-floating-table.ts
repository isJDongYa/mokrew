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
import { layoutWordTabs } from './word-tabs.js';
import { element } from '@mokrew/workbench/ui/elements';
import { object, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { WordFloatingFrame, WordFloatingPlacement } from './word-floating-layout.js';

export function prepareWordFloatingTable(frame: HTMLElement, source: Fields, frames: Map<string, WordFloatingFrame>): void {
  if (!(frame instanceof HTMLTableElement)) return;
  const id = stringValue(source.id);
  const position = object(source.floatingPosition);
  if (!id || !Object.keys(position).length) return;
  const x = object(position.horizontal), y = object(position.vertical);
  if (y.align === 'inline' || x.anchor === 'text' && x.offset === 0 && !x.align && y.anchor !== 'text' && y.offset === 0 && !y.align) return;
  const axis = (value: Fields, textReference: string) => ({
    relativeFrom: value.anchor === 'text' ? textReference : value.anchor,
    ...(value.align ? { align: value.align } : { offset: value.offset === .05 ? 0 : value.offset }),
  });
  frame.dataset.wordFloatingTableSource = id;
  frames.set(id, { frame, picture: { anchor: {
    horizontal: axis(x, 'column'), vertical: axis(y, 'paragraph'), wrap: 'square',
    distances: position.distances, allowOverlap: position.allowOverlap,
  } } });
}

export function wordFloatingTableOrigin(id: string): HTMLElement {
  const origin = element('div');
  origin.dataset.wordFloatingOrigin = id;
  origin.dataset.wordFloatingTableOrigin = '';
  Object.assign(origin.style, { position: 'relative', height: '0px', display: 'flow-root' });
  return origin;
}

export function measureWordFloatingTable(origin: HTMLElement, table: HTMLTableElement): DOMRect {
  // Absolute positioning keeps the table out of the paragraph flow during measurement.
  const authored = table.style.cssText;
  Object.assign(table.style, { position: 'absolute', left: '0', top: '0', margin: '0' });
  origin.append(table);
  try { layoutWordTabs(table); return table.getBoundingClientRect() }
  finally { table.remove(); table.style.cssText = authored }
}

export function paintWordFloatingTable(table: HTMLElement, item: WordFloatingPlacement): void {
  const tableOrigin = item.tableOrigin;
  if (!tableOrigin) return;
  table.dataset.wordFloatingAnchor = item.anchorParagraph;
  table.dataset.wordWrap = 'square';
  table.dataset.wordFloatingTable = '';
  Object.assign(table.style, { position: 'absolute', boxSizing: 'border-box', width: item.width + 'px', left: item.x - tableOrigin.x + 'px',
    top: item.y - tableOrigin.y + 'px', margin: '0', zIndex: '2' });
  tableOrigin.node.append(table);
}
