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
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { button, element } from '@mokrew/workbench/ui/elements';
import { itemAt, records, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';

type Anchor = { paragraphId: string; offset: number };
type Slide = { title?: string; body: string[] };

function* paragraphs(blocks: Fields[]): Generator<Fields, void, void> {
  for (const block of blocks) {
    if (block.type === 'paragraph') yield block;
    else if (block.type === 'table') {
      for (const row of records(block.rows)) for (const cell of records(row.cells)) yield* paragraphs(records(cell.blocks));
    } else if (block.type === 'content-control' || block.type === 'alt-chunk') yield* paragraphs(records(block.blocks));
  }
}

export function wordSelectionSlides(blocks: Fields[], selection: { start: Anchor; end: Anchor }): Slide[] {
  const slides: Slide[] = [];
  let collecting = false;
  for (const block of paragraphs(blocks)) {
    const start = block.id === selection.start.paragraphId;
    const end = block.id === selection.end.paragraphId;
    if (start) collecting = true;
    if (!collecting) continue;
    const source = stringValue(block.text);
    const from = start ? selection.start.offset : 0;
    const to = end ? selection.end.offset : source.length;
    const selected = source.slice(from, to);
    if (selected.trim()) {
      if (typeof block.outlineLevel === 'number' && block.outlineLevel >= 0 && block.outlineLevel < 9) {
        slides.push({ title: selected, body: [] });
      } else {
        if (!slides.length) slides.push({ body: [] });
        itemAt(slides,slides.length-1).body.push(selected);
      }
    }
    if (end) return slides;
  }
  return [];
}

export function showWordSelectionSlides(tools: OfficeTools, anchor: HTMLElement, slides: Slide[]): void {
  const label = (chinese: string, english: string) => tools.label([chinese, english]);
  const title = label('演示页序预览', 'Presentation order preview');
  const panel = element('section', 'menu word-presentation-preview');
  panel.setAttribute('role', 'dialog');
  panel.setAttribute('aria-label', title);
  const close = button(label('关闭', 'Close'), () => tools.app.popups.close(true), 'x');
  const heading = element('header', 'word-presentation-heading');
  heading.append(element('strong', '', title), close);
  panel.append(heading);
  if (slides.length) {
    const navigation = element('nav', 'word-presentation-order');
    navigation.setAttribute('aria-label', label('演示页序', 'Slide order'));
    const paper = element('article', 'word-presentation-paper');
    paper.setAttribute('aria-live', 'polite');
    const untitled = label('选定正文', 'Selected body');
    const rows = slides.map((slide, index) => {
      const item = button(`${index + 1}. ${slide.title ?? untitled}`, () => show(index));
      item.dataset.wordPresentationTarget = String(index + 1);
      return item;
    });
    function show(index: number): void {
      for (const [position, item] of rows.entries()) {
        if (position === index) item.setAttribute('aria-current', 'page');
        else item.removeAttribute('aria-current');
      }
      const slide = itemAt(slides, index);
      paper.dataset.wordPresentationPage = String(index + 1);
      paper.replaceChildren(element('h2', '', slide.title ?? untitled), ...slide.body.map(text => element('p', '', text)));
      paper.scrollTop = 0;
    }
    navigation.append(...rows);
    const pages = element('div', 'word-presentation-pages');
    pages.append(navigation, paper);
    panel.append(pages);
    show(0);
  } else panel.append(element('p', '', label('请先选中要预览的正文。', 'Select body text to preview its slide order.')));
  tools.app.popups.open(anchor.getBoundingClientRect(), panel, true, true);
  close.focus();
}
