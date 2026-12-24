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
import { itemAt } from '@mokrew/contracts/field-values';
import { button, element } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';

export type WordHeading = { id: string; title: string; level: number; page: number; control: HTMLButtonElement };
type Drop = 'before' | 'after';

export function wordHeadingTree(headings: readonly WordHeading[], collapsed: Set<string>, label: (text: Caption) => string,
  signal: AbortSignal, move?: {
    available: (heading: WordHeading) => boolean;
    accepts: (source: WordHeading, target: WordHeading, side: Drop) => boolean;
    commit: (source: WordHeading, target: WordHeading, side: Drop, anchor: HTMLElement) => void;
  }) {
  const tree = element('div', 'word-heading-tree');
  tree.setAttribute('role', 'tree');
  tree.setAttribute('aria-label', label(['标题', 'Headings']));
  let roving = 0;
  const levels: number[] = [];
  const entries = headings.map((heading, index) => {
    while (levels.length && itemAt(headings, itemAt(levels, levels.length-1)).level >= heading.level) levels.pop();
    const ancestors = [...levels];
    levels.push(index);
    const row = element('div', 'word-heading-row');
    row.style.setProperty('--word-heading-indent', Math.min(8, heading.level) * 9 + 'px');
    row.setAttribute('role', 'presentation');
    const expandable = (headings[index + 1]?.level ?? -1) > heading.level;
    const arrow = button('', () => toggle(index), 'chevron-right', 'word-heading-disclosure');
    arrow.tabIndex = -1;
    arrow.hidden = !expandable;
    const control = heading.control;
    control.setAttribute('role', 'treeitem');
    control.setAttribute('aria-level', String(heading.level + 1));
    control.dataset.wordHeading = heading.id;
    row.append(arrow, control);
    if (move?.available(heading)) {
      const grip = button(label(['拖动标题及其内容', 'Drag heading and contents']) + ' · ' + heading.title, () => {}, 'grip-vertical', 'word-heading-grip');
      grip.tabIndex = -1;
      grip.addEventListener('pointerdown', event => start(event, heading, grip), { signal });
      row.append(grip);
    }
    tree.append(row);
    return { heading, row, control, arrow, expandable, ancestors };
  });
  function sync() {
    for (const [index, entry] of entries.entries()) {
      const { heading, row, control, arrow, expandable, ancestors } = entry;
      row.hidden = ancestors.some(parent => collapsed.has(itemAt(headings, parent).id));
      control.tabIndex = index === roving && !row.hidden ? 0 : -1;
      if (!expandable) continue;
      const expanded = String(!collapsed.has(heading.id));
      control.setAttribute('aria-expanded', expanded);
      arrow.setAttribute('aria-expanded', expanded);
      arrow.setAttribute('aria-label', label(expanded === 'true' ? ['折叠标题 ', 'Collapse heading '] : ['展开标题 ', 'Expand heading ']) + heading.title);
    }
  }
  function toggle(index: number) {
    const { expandable, heading } = itemAt(entries, index);
    if (!expandable) return;
    if (!collapsed.delete(heading.id)) collapsed.add(heading.id);
    if (entries[roving]?.ancestors.includes(index)) roving = index;
    sync();
  }
  function focus(index: number) {
    const item = entries[index];
    if (!item || item.row.hidden) return;
    roving = index;
    sync();
    item.control.focus({ preventScroll: true });
    item.control.scrollIntoView({ block: 'nearest' });
  }
  tree.addEventListener('focusin', event => {
    const index = entries.findIndex(entry => entry.control === event.target);
    if (index >= 0 && index !== roving) { roving = index; sync() }
  }, { signal });
  tree.addEventListener('keydown', event => {
    const index = entries.findIndex(entry => entry.control === event.target);
    if (index < 0 || event.isComposing) return;
    const entry = itemAt(entries, index);
    const shown = entries.map((item, index) => item.row.hidden ? -1 : index).filter(index => index >= 0);
    const current = shown.indexOf(index);
    switch (event.key) {
      case 'ArrowDown': focus(shown[current + 1] ?? index); break;
      case 'ArrowUp': focus(shown[current - 1] ?? index); break;
      case 'Home': focus(shown[0] ?? index); break;
      case 'End': focus(shown.at(-1) ?? index); break;
      case 'ArrowLeft':
        if (entry.expandable && !collapsed.has(entry.heading.id)) toggle(index);
        else focus(entry.ancestors.at(-1) ?? index);
        break;
      case 'ArrowRight':
        if (entry.expandable && collapsed.has(entry.heading.id)) toggle(index);
        else if (entry.expandable) focus(index + 1);
        break;
      default: return;
    }
    event.preventDefault();
  }, { signal });
  function start(event: PointerEvent, heading: WordHeading, grip: HTMLButtonElement) {
    if (!move || event.button !== 0) return;
    event.preventDefault();
    const drag = new AbortController();
    const options = { signal: drag.signal };
    let target: { heading: WordHeading; row: HTMLElement; side: Drop } | undefined;
    let moved = false;
    const clear = () => {
      target?.row.removeAttribute('data-word-heading-drop');
      drag.abort();
      if (grip.hasPointerCapture(event.pointerId)) grip.releasePointerCapture(event.pointerId);
    };
    signal.addEventListener('abort', clear, { ...options, once: true });
    grip.addEventListener('lostpointercapture', clear, options);
    window.addEventListener('pointercancel', clear, options);
    window.addEventListener('keydown', next => {
      if (next.key === 'Escape' && !next.isComposing && moved) {
        next.preventDefault();
        clear();
      }
    }, options);
    window.addEventListener('pointermove', next => {
      if (next.pointerId !== event.pointerId) return;
      if (!moved && Math.hypot(next.clientX - event.clientX, next.clientY - event.clientY) < 5) return;
      if (!moved) { grip.setPointerCapture(event.pointerId); moved = true }
      target?.row.removeAttribute('data-word-heading-drop');
      target = undefined;
      const hit = document.elementFromPoint(next.clientX, next.clientY)?.closest('.word-heading-row');
      const entry = entries.find(item => item.row === hit);
      if (!entry) return;
      const bounds = entry.row.getBoundingClientRect();
      const side = next.clientY < bounds.top + bounds.height / 2 ? 'before' : 'after';
      if (!move.accepts(heading, entry.heading, side)) return;
      target = { heading: entry.heading, row: entry.row, side };
      entry.row.dataset.wordHeadingDrop = side;
    }, options);
    window.addEventListener('pointerup', next => {
      if (next.pointerId !== event.pointerId) return;
      clear();
      if (target) move.commit(heading, target.heading, target.side, target.row);
    }, options);
  }
  sync();
  return { tree, select(id: string) {
    for (const entry of entries) {
      if (entry.heading.id === id) entry.control.setAttribute('aria-current', 'location');
      else entry.control.removeAttribute('aria-current');
    }
  } };
}
