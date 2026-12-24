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
import { activateWordPaperControl, isWordFillControl, isFormatOnlyControl } from './word-control-design.js';
import { object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { element } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { WordEditingContext } from './word-editing.js';
import type { WordWorkbench } from './word-workbench.js';

export function wordPaperControls(context: WordEditingContext, ops: {
  view: WordWorkbench;
  design: { readonly active: boolean };
}) {
  const { app, wordEditable } = context;
  const local = (caption: Caption) => officeLabel(app, caption);
  return function mountWordPaperControls(paragraph: HTMLElement, runs: Fields[]): void {
    let current: HTMLElement | undefined;
    for (const part of [...paragraph.children]) {
      const id = part.getAttribute('data-word-control-run');
      if (!id) { current = undefined; continue }
      const control = list(context.model.contentControls).find(item => item.contentControlId === id);
      if (!control) { current = undefined; continue }
      if (current?.dataset.wordControlId !== id) {
        current = element('span', 'word-paper-control');
        current.dataset.wordControlId = id;
        current.dataset.wordContentControl = text(control.type);
        paragraph.insertBefore(current, part);
        const label = text(control.title) || text(control.type);
        if (ops.design.active && wordEditable()) current.dataset.wordControlDesign = label;
        if (context.document?.mode === 'edit' && context.review.mode === 'markup' && !context.previewing && (isWordFillControl(control)||isFormatOnlyControl(control))) {
          if (isFormatOnlyControl(control)) current.setAttribute('aria-readonly','true');
          else current.dataset.wordFillControl = id;
          current.dataset.wordFocusedControlLabel = label;
          const textControl = ['text', 'plain-text', 'rich-text'].includes(text(control.type));
          if (!textControl || !wordEditable()) current.tabIndex = 0;
          current.setAttribute('aria-label', label);
          if (textControl) {
            const owner = 'word:control:' + id;
            const contents = runs.filter(run => obj(run.contentControl).id === id).map(({ contentControl: _, ...run }) => run);
            const nativeText = contents.map(run => text(run.text)).join('');
            current.dataset.paragraph = owner;
            current.dataset.wordPaperText = '';
            current.dataset.wordTextControl = '';
            current.setAttribute('role', 'textbox');
            current.setAttribute('aria-multiline', String(control.multiline === true || control.type === 'rich-text'));
            current.spellcheck = false;
            if (context.formsProtected()) current.contentEditable = 'true';
            context.paragraphs.wordNodes.set(owner, { id: owner, type: 'paragraph', text: nativeText, runs: contents,
              wordPlainTextControl: control.type !== 'rich-text' });
            context.paragraphs.wordControlParagraphs.set(owner, control);
          } else {
            const anchor = current;
            anchor.contentEditable = 'false';
            anchor.setAttribute('role', control.type === 'checkbox' ? 'checkbox' : 'button');
            if (control.type === 'checkbox') anchor.setAttribute('aria-checked', String(control.checked === true));
            const activate = (event: Event) => {
              event.preventDefault();
              event.stopPropagation();
              activateWordPaperControl(ops.view, anchor, control);
            };
            anchor.addEventListener('click', activate);
            anchor.addEventListener('keydown', event => {
              if (!event.isComposing && !event.repeat && (event.key === 'Enter' || event.key === ' ')) activate(event);
            });
          }
        } else if (!isWordFillControl(control)) {
          current.contentEditable = 'false';
          current.title = local(['此内容控件已锁定', 'This content control is locked']);
        }
      }
      current?.append(part);
    }
  };
}
