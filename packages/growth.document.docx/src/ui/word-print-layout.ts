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
import type { PrintablePage } from '@mokrew/workbench/ui/values';

export type WordPrintLayout = 'single' | 'two' | 'four' | 'booklet';
export type WordPrintBinding = 'left' | 'right';
export type WordPrintPaper = PrintablePage & { index: number; label: string };
export type WordPrintSide = WordPrintPaper & { sheet?: number; face?: 'front' | 'back' };

export function wordPrintSides(papers: WordPrintPaper[], layout: WordPrintLayout, binding: WordPrintBinding,
  pagesPerBooklet: number): WordPrintSide[] {
  const first = papers[0];
  if (layout === 'single' || !first) return papers;
  const booklet = layout === 'booklet';
  const cols = 2;
  const rows = layout === 'four' ? 2 : 1;
  const width = rows === 2 ? first.width : Math.max(first.width, first.height);
  const height = rows === 2 ? first.height : Math.min(first.width, first.height);
  const sides: WordPrintSide[] = [];

  function addSide(pages: readonly (WordPrintPaper | undefined)[]): void {
    const index = sides.length + 1;
    const sheet = Math.ceil(index / 2);
    const face = index % 2 ? 'front' : 'back';
    const label = booklet ? sheet + (face === 'front' ? 'F' : 'B') : String(index);
    const node = element('div', 'word-print-paper word-print-imposed');
    node.dataset.wordPrintOutputSide = String(index);
    node.dataset.wordPrintLabel = label;
    if (booklet) {
      node.dataset.wordPrintSheet = String(sheet);
      node.dataset.wordPrintFace = face;
    }
    node.style.inlineSize = width + 'px';
    node.style.blockSize = height + 'px';
    node.style.gridTemplateColumns = `repeat(${cols}, minmax(0, 1fr))`;
    node.style.gridTemplateRows = `repeat(${rows}, minmax(0, 1fr))`;
    for (let i = 0; i < rows * cols; i++) {
      const page = pages[i];
      const slot = element('div', 'word-print-slot');
      slot.dataset.wordPrintSource = page ? String(page.index) : '';
      if (page) {
        const scale = Math.min(width / cols / page.width, height / rows / page.height);
        page.node.style.zoom = String(scale);
        slot.append(page.node);
      } else slot.setAttribute('aria-hidden', 'true');
      node.append(slot);
    }
    sides.push({ node, index, label, width, height, ...(booklet ? { sheet, face } : {}) });
  }

  if (!booklet) {
    const count = rows * cols;
    for (let start = 0; start < papers.length; start += count) addSide(papers.slice(start, start + count));
  } else {
    const perBooklet = pagesPerBooklet > 0 ? Math.ceil(pagesPerBooklet / 4) * 4 : papers.length;
    const pair = (left?: WordPrintPaper, right?: WordPrintPaper) => binding === 'right' ? [right, left] : [left, right];
    for (let start = 0; start < papers.length; start += perBooklet) {
      const signature = papers.slice(start, start + perBooklet);
      const padded = Math.ceil(signature.length / 4) * 4;
      for (let first = 0, last = padded - 1; first < last; first += 2, last -= 2) {
        addSide(pair(signature[last], signature[first]));
        addSide(pair(signature[first + 1], signature[last - 1]));
      }
    }
  }
  return sides;
}
