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
import { cloneWordElement } from './word-dom.js';
import { button, element } from '@mokrew/workbench/ui/elements';
import type { WordPrintSide } from './word-print-layout.js';

function thumbnailPaper(source: HTMLElement): HTMLElement {
  const clone = cloneWordElement(source, HTMLElement, true);
  for (const paper of [clone, ...clone.querySelectorAll<HTMLElement>('.word-print-paper')]) {
    paper.classList.replace('word-print-paper', 'word-print-thumbnail-paper');
    for (const name of ['data-word-print-page', 'data-word-print-label', 'data-word-print-output-side',
      'data-word-print-sheet', 'data-word-print-face', 'data-word-print-source']) paper.removeAttribute(name);
  }
  for (const child of clone.querySelectorAll<HTMLElement>('[id], [data-word-print-comment], [data-word-revision]')) {
    for (const name of ['id', 'data-word-print-comment', 'data-word-revision']) child.removeAttribute(name);
  }
  clone.style.removeProperty('zoom');
  return clone;
}

export function wordPrintThumbnails(label: string, select: (index: number) => void) {
  const rail = element('nav', 'word-print-thumbnails');
  rail.setAttribute('aria-label', label);
  let width = 100;
  let cards: { control: HTMLButtonElement; frame: HTMLElement; paper: WordPrintSide }[] = [];
  const visible = new Map<Element, HTMLElement>();
  const observer = new IntersectionObserver(entries => {
    for (const { target, isIntersecting } of entries) {
      const frame = visible.get(target);
      if (isIntersecting && frame && !frame.firstElementChild) {
        const paper = cards[Number(target.getAttribute('data-word-print-thumbnail'))];
        if (paper) frame.append(thumbnailPaper(paper.paper.node));
      }
    }
  }, { root: rail, rootMargin: '60px' });

  function resize(size: number): void {
    width = size;
    rail.style.setProperty('--word-print-thumb-width', width + 'px');
    for (const { frame, paper } of cards) {
      frame.style.setProperty('--word-print-thumb-scale', String(width / paper.width));
    }
  }
  function mount(papers: readonly WordPrintSide[], caption: (paper: WordPrintSide) => string): void {
    observer.disconnect();
    visible.clear();
    cards = papers.map((paper, index) => {
      const title = caption(paper);
      const control = button(title, () => select(index), undefined, 'word-print-thumbnail');
      control.dataset.wordPrintThumbnail = String(index);
      const frame = element('span', 'word-print-thumbnail-frame');
      frame.style.aspectRatio = paper.width + ' / ' + paper.height;
      frame.inert = true;
      frame.setAttribute('aria-hidden', 'true');
      const number = element('span', 'word-print-thumbnail-label', paper.label || String(paper.index));
      number.setAttribute('aria-hidden', 'true');
      control.replaceChildren(frame, number);
      visible.set(control, frame);
      return { control, frame, paper };
    });
    rail.replaceChildren(...cards.map(card => card.control));
    rail.hidden = !cards.length;
    resize(width);
    for (const { control } of cards) observer.observe(control);
  }
  function selected(index: number, reveal = false): void {
    for (const [ordinal, { control }] of cards.entries()) {
      if (index === ordinal) control.setAttribute('aria-current', 'page');
      else control.removeAttribute('aria-current');
    }
    if (reveal) cards[index]?.control.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }
  rail.addEventListener('keydown', event => {
    const target = event.target;
    if (!(target instanceof HTMLButtonElement)) return;
    const index = Number(target.dataset.wordPrintThumbnail);
    if (!cards[index]) return;
    if (event.key === 'Enter') {
      event.preventDefault();
      if (!event.repeat) select(index);
      return;
    }
    const next = { ArrowUp: index - 1, ArrowLeft: index - 1, ArrowDown: index + 1, ArrowRight: index + 1,
      Home: 0, End: cards.length - 1 }[event.key];
    if (next === undefined || !cards[next]) return;
    event.preventDefault();
    cards[next].control.focus();
  });
  return { rail, mount, resize, selected, dispose: () => observer.disconnect() };
}
