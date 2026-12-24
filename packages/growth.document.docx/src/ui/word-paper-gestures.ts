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
import { wordPageStoryTarget } from './word-page-story.js';
import { wordFragmentStart } from './word/render/word-paragraph-flow.js';
import { wordParagraphSelection } from './word-paragraphs.js';
import { isList, object as obj, records as list, stringValue as text } from '@mokrew/contracts/field-values';
import { inlineText } from '@mokrew/document/ui/document-inline';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { WordHistorySelection } from './word-paper-input.js';
import type { WordEditingContext, createWordEditing } from './word-editing.js';
import type { WordInteractionHost } from './word-selection-commands.js';

export function bindWordGestures(context: WordEditingContext, wordEditing: ReturnType<typeof createWordEditing>,
    ops: WordInteractionHost, showWordFormatBar: (event?: MouseEvent) => void) {
  const { app, ribbon, host, wordSurface, documentRoot, wordEditable, currentWordRange } = context;
  const { reading, properties, navigation } = ops;
  const { wordNodes } = context.paragraphs;
  const local = (caption: Caption) => officeLabel(app, caption);

  let wordFocusBeforeTool: { range: WordHistorySelection; revision: number } | undefined;
  documentRoot.addEventListener('keydown', event => {
    if (event.key !== 'F7' || event.defaultPrevented || event.isComposing
      || wordEditing.typing.events.composing || event.altKey || event.ctrlKey || event.metaKey || event.shiftKey
      || !(event.target instanceof HTMLElement) || event.target.closest('input,textarea,select,dialog')) return;
    event.preventDefault();
    if (!event.repeat) wordEditing.proofing.scan(ribbon);
  }, { signal: context.lifetime });
  host.addEventListener('keydown', event => {
    if (!context.document) return;
    if (event.key !== 'F6' || event.isComposing || wordEditing.typing.events.composing
      || event.altKey || event.ctrlKey || event.metaKey || !(event.target instanceof HTMLElement)
      || event.target.closest('dialog[open], .form-popover, .overlay-layer')) return;
    const surfaces = [documentRoot, ribbon.hidden ? reading : ribbon, navigation, properties, ops.comments.pane]
      .filter(node => !node.hidden && node.getClientRects().length);
    const target=event.target;
    const from = surfaces.findIndex(node => node === target || node.contains(target));
    const direction = event.shiftKey ? -1 : 1;
    const next = surfaces[(Math.max(0, from) + direction + surfaces.length) % surfaces.length];
    if (!next) return;
    event.preventDefault();
    if (surfaces[from] === documentRoot) {
      const range = currentWordRange();
      wordFocusBeforeTool = range ? { range, revision: context.document.revision } : undefined;
    }
    if (next === documentRoot) {
      const retained = wordFocusBeforeTool?.revision === context.document.revision ? wordFocusBeforeTool.range : currentWordRange();
      wordFocusBeforeTool = undefined;
      if (!retained || !context.place(retained, true)) documentRoot.focus({ preventScroll: true });
      return;
    }
    const tab = next === ribbon && ribbon.querySelector<HTMLElement>('[role=tab][aria-selected=true]');
    const chosen = tab && tab.getClientRects().length ? tab : [...next.querySelectorAll<HTMLElement>('button:not(:disabled), input:not(:disabled)')]
      .find(control => control.getClientRects().length);
    chosen?.focus({ preventScroll: true });
  }, { signal: context.lifetime });
  documentRoot.addEventListener('input', () => context.formatBar?.(), { signal: context.lifetime });
  documentRoot.addEventListener('mousedown', event => {
    if (!wordEditable() || event.detail !== 3 || event.button !== 0
      || event.shiftKey || event.altKey || event.metaKey || event.ctrlKey || !(event.target instanceof Element)
      || event.target.closest('button, input, select, [data-word-picture], [data-word-equation-ordinal]')) return;
    const paragraph = wordSurface.bodyParagraph(event.target);
    const id = paragraph?.dataset.paragraph;
    const model = id && wordNodes.get(id);
    if (!paragraph || !id || !model || !ops.signal || !context.place(wordParagraphSelection(id, 0, text(model.text).length), true)) return;
    event.preventDefault();
    const gestures = new AbortController();
    const lifetime = ops.signal;
    const stop = () => { gestures.abort(); lifetime.removeEventListener('abort', stop) };
    const container = paragraph.closest('[data-word-cell], .word-page-story, .word-note-entry, .word-text-box');
    lifetime.addEventListener('abort', stop, { once: true });
    window.addEventListener('mousemove', pointer => {
      if (!(pointer.buttons & 1)) { stop(); return }
      if (Math.hypot(pointer.clientX - event.clientX, pointer.clientY - event.clientY) < 4) return;
      const location = window.document.caretRangeFromPoint(pointer.clientX, pointer.clientY);
      const next = location && wordSurface.bodyParagraph(location.startContainer);
      const nextId = next?.dataset.paragraph;
      const nextModel = nextId && wordNodes.get(nextId);
      if (!next || !nextId || !nextModel || next.closest('[data-word-cell], .word-page-story, .word-note-entry, .word-text-box') !== container) return;
      const backward = nextId !== id && Boolean(next.compareDocumentPosition(paragraph) & Node.DOCUMENT_POSITION_FOLLOWING);
      const start = { paragraphId: backward ? nextId : id, offset: 0 };
      const end = backward ? { paragraphId: id, offset: text(model.text).length }
        : { paragraphId: nextId, offset: text(nextModel.text).length };
      context.place({ start, end, backward }, false);
    }, { capture: true, signal: gestures.signal });
    window.addEventListener('mouseup', released => {
      if (released.button !== 0) return;
      stop();
      showWordFormatBar(released);
    }, { capture: true, signal: gestures.signal });
    window.addEventListener('blur', stop, { signal: gestures.signal });
    window.addEventListener('keydown', key => { if (key.key === 'Escape') stop() }, { signal: gestures.signal });
  }, { capture: true, signal: context.lifetime });
  documentRoot.addEventListener('click', event => {
    if (ops.equations?.editSlot(event.target, true)) {event.preventDefault();return}
    if (!wordEditable() || event.button!==0 || event.shiftKey || event.altKey || event.ctrlKey || event.metaKey) return;
    const target=event.target instanceof Element ? event.target.closest<HTMLElement>('p[data-paragraph]') : null;
    const paragraphId=target?.dataset.paragraph;
    if(!paragraphId)return;
    const current=context.model;
    const table=list(current.manualContents).find(item=>isList(item.paragraphIds)&&item.paragraphIds.includes(paragraphId));
    if(!table||table.locked||!isList(table.paragraphIds))return;
    const rank=table.paragraphIds.indexOf(paragraphId)+1;
    const content=text(list(current.blocks).find(b=>b.id===paragraphId)?.text);
    const tab=content.indexOf('\t');
    if(tab<0)return;
    const range=currentWordRange();
    if(!range||range.start.paragraphId!==paragraphId||range.end.paragraphId!==paragraphId||range.start.offset!==range.end.offset)return;
    const right=range.start.offset>tab,entry=right?content.slice(tab+1):content.slice(0,tab);
    if(right?entry!==String(rank):!['标题 '+rank,'Heading '+rank].includes(entry))return;
    context.place(wordParagraphSelection(paragraphId,right?tab+1:0,right?content.length:tab),false);
  }, { signal: context.lifetime });

  documentRoot.addEventListener('dblclick', event => {
    if (ops.equations?.editSlot(event.target)) { event.preventDefault(); return }
    if (editWordTextBox(event.target)) { event.preventDefault(); return }
    const region = event.target instanceof Element ? event.target.closest<HTMLElement>('[data-word-story]') : null;
    const target = region && wordPageStoryTarget(region);
    if (target) {
      event.preventDefault();
      if (!region.hasAttribute('data-word-story-active')) ops.pageEditor.enter(region, target, event);
      return;
    }
    if (context.inStory && event.target instanceof Element && event.target.closest('.office-page')) {
      event.preventDefault();
      ops.closeStory();
      return;
    }
    const paragraph = context.selection.wordInputTarget(event.target);
    if (paragraph && !documentRoot.isContentEditable && !(event.target instanceof HTMLTextAreaElement)) wordEditing.paragraph.edit(paragraph);
  }, { signal: context.lifetime });
  function editWordTextBox(target: EventTarget | null): boolean {
    if (!(target instanceof Element) || target.closest('textarea') || !wordEditable() || context.model.trackChanges === true) return false;
    const frame = target.closest<HTMLElement>('[data-word-text-box]');
    if (target.closest('[data-word-paper-text]')?.closest('[data-word-text-box]')) return false;
    const body = frame?.querySelector<HTMLElement>('[data-word-paper-text][data-paragraph]');
    if (body?.dataset.paragraph) {
      const offset = wordFragmentStart(body);
      return context.place(wordParagraphSelection(body.dataset.paragraph, offset, offset), true) ?? false;
    }
    const drawingId = frame?.dataset.wordTextBox;
    const drawing = drawingId ? context.graphics.get(drawingId) : undefined;
    const box = obj(drawing?.box);
    if (!frame || !drawingId || box.simple !== true || box.continuation === true) return false;
    const value = list(box.paragraphs).map(paragraph => text(paragraph.text)).join('\n');
    const label = box.wordArtPreset ? local(['艺术字正文', 'WordArt text']) : local(['文本框内容', 'Text box contents']);
    inlineText(frame, label, value, next =>
      app.act(() => context.write({ command: { kind: 'word.setTextBoxText', drawingId, text: next } })));
    return true;
  }

  return { editWordTextBox };
}
