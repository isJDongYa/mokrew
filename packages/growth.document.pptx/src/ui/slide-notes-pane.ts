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
import { button, element } from '@mokrew/workbench/ui/elements';
import { itemAt, object, records, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { trackPointer } from '@mokrew/workbench/ui/pointer-gesture';

type NoteDraftText = { text: string; breaks: number[] };

type NoteDraft = NoteDraftText & {
  id: string;
  expected: readonly string[];
  selected: number;
  pending?: Promise<void>;
  editable: boolean;
};

export function slideNoteIssue(app: Workbench, slide: Fields): string {
  if (!object(slide.notes).bodyIssue) return '';
  return officeLabel(app, ['无法唯一定位备注正文。本页备注只能阅读。', 'Cannot identify one speaker notes body. Notes on this slide are read-only.']);
}

export function mountSlideNotesPane(app: Workbench, pane: HTMLElement,
  apply: (id: string, paragraphTexts: readonly string[], expectedParagraphTexts: readonly string[]) => Promise<void>,
  signal: AbortSignal) {
  const label = officeLabel(app, ['讲者备注', 'Speaker notes']);
  const divider = element('div', 'office-notes-divider');
  divider.tabIndex = 0;
  divider.setAttribute('role', 'separator');
  divider.setAttribute('aria-orientation', 'horizontal');
  divider.setAttribute('aria-label', officeLabel(app, ['调整备注窗格高度', 'Resize notes pane']));
  const list = element('div', 'office-notes-navigator');
  list.setAttribute('role', 'group');
  list.setAttribute('aria-label', officeLabel(app, ['备注段落', 'Notes paragraphs']));
  const editor = element('textarea');
  editor.placeholder = label;
  editor.setAttribute('aria-label', label);
  pane.append(divider, list, editor);
  const drafts = new Map<string, NoteDraft>();
  const views = new Map<string, { start: number; end: number; scrollTop: number }>();
  const heightKey = app.storage(':pptx-notes-height');
  const minimumHeight = 44;
  let height = Number(localStorage.getItem(heightKey)) || 56;
  let resizeObserver: ResizeObserver | undefined;
  let active: NoteDraft | undefined;
  let composition: { draft: NoteDraft; start: number; end: number; canceled: boolean } | undefined;
  let history: NoteDraftText[] = [];
  let historyIndex = 0;

  function size(requested: number): number {
    const maximum = Math.max(minimumHeight, Math.min(520, Math.floor((pane.parentElement?.clientHeight || 400) * .55)));
    const clamped = Math.max(minimumHeight, Math.min(maximum, Math.round(requested)));
    pane.style.blockSize = clamped + 'px';
    divider.setAttribute('aria-valuemin', String(minimumHeight));
    divider.setAttribute('aria-valuemax', String(maximum));
    divider.setAttribute('aria-valuenow', String(clamped));
    return clamped;
  }
  function storeSize(requested: number): void {
    height = size(requested);
    localStorage.setItem(heightKey, String(height));
  }
  divider.addEventListener('pointerdown', start => {
    if (start.button !== 0) return;
    start.preventDefault();
    divider.focus({ preventScroll: true });
    const origin = pane.offsetHeight;
    trackPointer(start, signal, (event, preview) => {
      preview(() => size(origin + start.clientY - event.clientY));
    }, end => {
      if (end) storeSize(origin + start.clientY - end.clientY);
      else size(height);
    });
  }, { signal });
  divider.addEventListener('keydown', event => {
    const direction = Number(event.key === 'ArrowUp') - Number(event.key === 'ArrowDown');
    if (!direction) return;
    event.preventDefault();
    event.stopPropagation();
    storeSize(pane.offsetHeight + direction * (event.shiftKey ? 40 : 16));
  }, { signal });
  signal.addEventListener('abort', () => resizeObserver?.disconnect(), { once: true });

  function redraw(): void {
    if (!active) return;
    list.hidden = active.breaks.length === 0;
    list.replaceChildren(...noteDraftParagraphs(active).map((text, index) => {
      const caption = text.replace(/\s+/gu, ' ').trim() || officeLabel(app, ['空白段落', 'Blank paragraph']);
      const row = button(`${index + 1}. ${caption}`, () => locate(index), undefined, 'office-notes-navigator-item');
      row.dataset.noteParagraph = String(index + 1);
      row.title = caption;
      if (active?.selected === index) row.setAttribute('aria-current', 'true');
      return row;
    }));
  }

  function locate(index: number): void {
    if (!active) return;
    const range = ranges(active)[index];
    if (!range) return;
    editor.focus({ preventScroll: true });
    editor.setSelectionRange(range.start, range.end);
    revealRange(editor, range.start);
    syncPosition();
  }

  function syncPosition(): void {
    if (!active || composition) return;
    const index = Math.max(0, ranges(active).findIndex(({ end }) => editor.selectionEnd <= end));
    if (active.selected === index) return;
    active.selected = index;
    for (const [position, child] of [...list.children].entries()) {
      if (position === index) child.setAttribute('aria-current', 'true');
      else child.removeAttribute('aria-current');
    }
  }

  function capture(event?: Event): void {
    if (!active?.editable || composition?.draft === active || event instanceof InputEvent && event.isComposing) return;
    const value = editor.value;
    const inputType = event instanceof InputEvent ? event.inputType : '';
    const direction = inputType === 'historyUndo' ? -1 : inputType === 'historyRedo' ? 1 : 0;
    let restored = false;
    if (direction) {
      for (let index = historyIndex + direction; index >= 0 && index < history.length; index += direction) {
        const snapshot = itemAt(history, index);
        if (snapshot.text !== value) continue;
        // The textarea's history only restores characters. Restore hard paragraph breaks too.
        active.text = snapshot.text;
        active.breaks = snapshot.breaks;
        historyIndex = index;
        restored = true;
        break;
      }
    }
    if (!restored) {
      if (active.text === value) return;
      updateBreaks(active, value);
      history.length = historyIndex + 1;
      history.push({ text: active.text, breaks: active.breaks });
      historyIndex += 1;
    }
    drafts.set(active.id, active);
    active.selected = ranges(active).findIndex(({ end }) => editor.selectionEnd <= end);
    redraw();
  }

  function showDraft(draft: NoteDraft): void {
    if (active) views.set(active.id, { start: editor.selectionStart, end: editor.selectionEnd, scrollTop: editor.scrollTop });
    composition = undefined;
    active = draft;
    editor.value = draft.text;
    const view = views.get(draft.id);
    editor.setSelectionRange(view?.start ?? 0, view?.end ?? 0);
    editor.scrollTop = view?.scrollTop ?? 0;
    active.selected = Math.max(0, ranges(draft).findIndex(({ end }) => editor.selectionEnd <= end));
    history = [{ text: draft.text, breaks: draft.breaks }];
    historyIndex = 0;
    redraw();
  }

  function flush(draft = active): Promise<void> | undefined {
    if (!draft?.editable) return undefined;
    if (draft === active) capture();
    if (draft.pending) return draft.pending.then(() => flush(draft));
    const paragraphs = noteDraftParagraphs(draft);
    if (sameNoteParagraphs(paragraphs, draft.expected)) { drafts.delete(draft.id); return undefined }
    draft.pending = apply(draft.id, paragraphs, draft.expected).then(() => {
      draft.expected = paragraphs;
      if (sameNoteParagraphs(noteDraftParagraphs(draft), paragraphs)) drafts.delete(draft.id);
    }).finally(() => { draft.pending = undefined });
    return draft.pending;
  }

  function leave(draft = active): void {
    const task = flush(draft);
    if (task) app.act(() => task);
  }

  editor.addEventListener('focus', () => { if (editor.title) app.alert(editor.title) }, { signal });
  editor.addEventListener('input', capture, { signal });
  editor.addEventListener('compositionstart', () => {
    capture();
    composition = active?.editable ? { draft: active, start: editor.selectionStart, end: editor.selectionEnd, canceled: false } : undefined;
  }, { signal });
  editor.addEventListener('keydown', event => {
    if (event.key === 'Escape' && composition) {
      composition.canceled = true;
      event.stopPropagation();
    }
  }, { signal });
  editor.addEventListener('compositionend', event => {
    const finished = composition;
    composition = undefined;
    if (!finished || finished.draft !== active) return;
    if (finished.canceled || !event.data) {
      if (editor.value !== finished.draft.text) {
        editor.value = finished.draft.text;
        editor.setSelectionRange(finished.start, finished.end);
      }
      return;
    }
    capture();
    if (!pane.contains(editor.ownerDocument.activeElement)) leave();
  }, { signal });
  for (const event of ['select', 'keyup', 'pointerup']) editor.addEventListener(event, syncPosition, { signal });
  pane.addEventListener('focusout', event => {
    if (!(event.relatedTarget instanceof Node) || !pane.contains(event.relatedTarget)) leave();
  }, { signal });

  return {
    show(slide: Fields, editable: boolean) {
      const id = stringValue(slide.id);
      if (!id) return;
      if (!resizeObserver && pane.parentElement) {
        resizeObserver = new ResizeObserver(() => size(height));
        resizeObserver.observe(pane.parentElement);
        size(height);
      }
      const issue = slideNoteIssue(app, slide);
      editor.title = issue;
      editor.setAttribute('aria-description', issue);
      editable = editable && !issue;
      const paragraphs = slideNoteParagraphs(slide);
      if (active?.id !== id) {
        leave();
        showDraft(drafts.get(id) ?? newDraft(id, paragraphs, editable));
        pane.dataset.slide = id;
      } else if (!composition && !drafts.has(id) && !sameNoteParagraphs(active.expected, paragraphs)) {
        showDraft(newDraft(id, paragraphs, editable));
      }
      if (active) active.editable = editable;
      editor.readOnly = !editable;
    },
    flush,
    get focused() { return pane.contains(document.activeElement) },
    get pending() { return Boolean(active?.pending) },
    get hasDraft() { return [...drafts.values()].some(draft => !sameNoteParagraphs(noteDraftParagraphs(draft), draft.expected)) },
  };
}

export function slideNoteParagraphs(slide: Fields): string[] {
  const notes = object(slide.notes);
  if (notes.bodyIssue) return stringValue(notes.text).split('\n');
  const direct = records(notes.paragraphs);
  const shapes = records(notes.elements);
  const body = shapes.find(shape => object(shape.placeholder).type === 'body' && shape.textBody);
  const paragraphs = direct.length ? direct : records(object(body?.textBody).paragraphs);
  return paragraphs.length ? paragraphs.map(paragraph => typeof paragraph.text === 'string' ? paragraph.text
    : records(paragraph.runs).map(run => stringValue(run.text)).join('')) : [stringValue(notes.text)];
}

function newDraft(id: string, paragraphs: readonly string[], editable: boolean): NoteDraft {
  return { id, expected: paragraphs, ...createNoteDraftText(paragraphs), selected: 0, editable };
}

export function createNoteDraftText(paragraphs: readonly string[]): NoteDraftText {
  let offset = 0;
  const breaks = paragraphs.slice(0, -1).map(part => {
    offset += part.length + 1;
    return offset - 1;
  });
  return { text: paragraphs.join('\n'), breaks };
}

export function sameNoteParagraphs(left: readonly string[], right: readonly string[]): boolean {
  return left.length === right.length && left.every((part, index) => part === right[index]);
}

export function noteDraftParagraphs(draft: NoteDraftText) {
  return ranges(draft).map(({ start, end }) => draft.text.slice(start, end));
}

function ranges(draft: NoteDraftText) {
  let start = 0;
  return [...draft.breaks, draft.text.length].map(end => {
    const range = { start, end };
    start = end + 1;
    return range;
  });
}

export function updateBreaks(draft: NoteDraftText, value: string): void {
  if (draft.text === value) return;
  const previous = draft.text;
  let start = 0;
  let oldEnd = previous.length;
  let newEnd = value.length;
  while (start < oldEnd && start < newEnd && previous[start] === value[start]) start++;
  while (oldEnd > start && newEnd > start && previous[oldEnd - 1] === value[newEnd - 1]) { oldEnd--; newEnd-- }
  const inserted = [...value.slice(start, newEnd).matchAll(/\n/gu)].map(({ index }) => start + index);
  draft.breaks = [...draft.breaks.filter(offset => offset < start), ...inserted,
    ...draft.breaks.filter(offset => offset >= oldEnd).map(offset => offset + newEnd - oldEnd)];
  draft.text = value;
}

function revealRange(editor: HTMLTextAreaElement, start: number): void {
  const style = getComputedStyle(editor);
  const mirror = element('div');
  mirror.style.cssText = `position:absolute; visibility:hidden; inset:0 auto auto 0; pointer-events:none; box-sizing:border-box;
    width:${editor.clientWidth}px; padding:${style.padding}; font:${style.font}; letter-spacing:${style.letterSpacing};
    line-height:${style.lineHeight}; white-space:pre-wrap; overflow-wrap:break-word;`;
  const anchor = element('span', '', '\u200b');
  mirror.append(editor.value.slice(0, start), anchor, editor.value.slice(start));
  editor.ownerDocument.body.append(mirror);
  editor.scrollTop = anchor.offsetTop - parseFloat(style.paddingTop);
  mirror.remove();
}
