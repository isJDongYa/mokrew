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
import { wordPaperSelection } from './word-paper-input.js';
import type { createWordEditing, WordEditingContext } from './word-editing.js';

export function mountWordControlHandoff(context: WordEditingContext, wordEditing: ReturnType<typeof createWordEditing>,
  properties: HTMLElement, flushWordRibbon: () => void) {
  const { app, documentRoot, ribbon, scheduleRibbon, wordEditable } = context;
  let wordControlPress: { pointer: number; revision: number; repaint: boolean } | undefined;
  const endWordControlPress = (event: Event) => {
    if (!wordControlPress || (event instanceof PointerEvent && event.pointerId!==wordControlPress.pointer)) return;
    const { repaint }=wordControlPress;
    wordControlPress=undefined;
    if (repaint && !context.lifetime.aborted) scheduleRibbon();
  };
  for (const name of ['pointerup','pointercancel','blur']) {
    window.addEventListener(name,endWordControlPress,{capture:name!=='blur',signal:context.lifetime});
  }
  // A composition commit can repaginate the document and replace the toolbar.
  // Activate the fresh control only after the new caret has been recorded.
  for (const surface of [ribbon, properties]) {
    const control = (event: Event) => event.target instanceof Element
      ? event.target.closest<HTMLElement>('.word-font-combo input[aria-label], .word-inspector-number input[aria-label], button[data-word-style-tile], button[aria-label].office-action, button[aria-label].office-group-trigger')
      : null;
    surface.addEventListener('pointerdown', event => {
      if (event.button!==0 || !event.isPrimary || !control(event) || !context.document) return;
      if (wordEditing.typing.events.composing) {
        wordEditing.typing.events.prepareHandoff();
        event.preventDefault();
      }
      else wordControlPress={pointer:event.pointerId,revision:context.document.revision,repaint:!!wordControlPress?.repaint};
    }, { capture: true, signal: context.lifetime });
    surface.addEventListener('click', event => {
      const target = control(event);
      if (!target || event.button !== 0 || !wordEditing.typing.events.composing) return;
      event.preventDefault();
      event.stopImmediatePropagation();
      const selector = target.classList.contains('office-group-trigger')
        ? 'button.office-group-trigger[aria-label="' + CSS.escape(target.getAttribute('aria-label') ?? '') + '"]'
        : target.dataset.wordStyleTile
        ? 'button[data-word-style-tile="' + CSS.escape(target.dataset.wordStyleTile) + '"]'
        : target.localName + '[aria-label="' + CSS.escape(target.getAttribute('aria-label') ?? '') + '"]';
      const interaction = wordEditing.typing.interaction;
      const owner = context.document?.id;
      app.act(async () => {
        if (!await wordEditing.typing.events.finish()) return;
        await context.pending;
        if (context.lifetime.aborted || context.document?.id !== owner || interaction !== wordEditing.typing.interaction || !wordEditable()) return;
        flushWordRibbon();
        const next = [...surface.querySelectorAll<HTMLElement>(selector)].find(node => node.getClientRects().length && !node.matches(':disabled'));
        if (next instanceof HTMLInputElement && next.closest('.word-inspector-number')) {
          next.focus({ preventScroll: true });
          next.select();
        } else next?.click();
      });
    }, { capture: true, signal: context.lifetime });
  }
  // Mouse commands keep the editor's caret and direction. Keyboard navigation can still focus the ribbon.
  ribbon.addEventListener('mousedown', event => {
    if (event.button !== 0 || wordEditing.typing.events.composing
      || !documentRoot.contains(window.document.activeElement) || !(event.target instanceof Element)) return;
    if (event.target.closest('button') && wordPaperSelection(documentRoot)) event.preventDefault();
  }, { signal: context.lifetime });
  return function holdRefresh() {
    if (wordControlPress && wordControlPress.revision === context.document?.revision) {
      wordControlPress.repaint = true;
      return true;
    }
    return false;
  };
}
