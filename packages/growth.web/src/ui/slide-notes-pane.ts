import { button, element } from './dom.js';
import { object, officeLabel, records, stringValue } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';
import type { Workbench } from './web.js';

type NoteDraftText = { text: string; breaks: number[] };

type NoteDraft = NoteDraftText & {
  id: string;
  expected: readonly string[];
  selected: number;
  pending?: Promise<void>;
  editable: boolean;
};

export function mountSlideNotesPane(app: Workbench, pane: HTMLElement,
  apply: (id: string, paragraphTexts: readonly string[], expectedParagraphTexts: readonly string[]) => Promise<void>) {
  const label = officeLabel(app, ['讲者备注', 'Speaker notes']);
  const list = element('div', 'office-notes-navigator');
  list.setAttribute('role', 'group');
  list.setAttribute('aria-label', officeLabel(app, ['备注段落', 'Notes paragraphs']));
  const editor = element('textarea');
  editor.placeholder = label;
  editor.setAttribute('aria-label', label);
  pane.append(list, editor);
  const drafts = new Map<string, NoteDraft>();
  let active: NoteDraft | undefined;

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
    active.selected = index;
    for (const [position, child] of [...list.children].entries()) {
      if (position === index) child.setAttribute('aria-current', 'true');
      else child.removeAttribute('aria-current');
    }
    editor.focus({ preventScroll: true });
    editor.setSelectionRange(range.start, range.end);
    revealRange(editor, range.start);
  }

  function capture(): void {
    if (!active?.editable || active.text === editor.value) return;
    updateBreaks(active, editor.value);
    drafts.set(active.id, active);
    active.selected = ranges(active).findIndex(({ end }) => editor.selectionEnd <= end);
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

  editor.addEventListener('input', capture);
  pane.addEventListener('focusout', event => {
    if (!(event.relatedTarget instanceof Node) || !pane.contains(event.relatedTarget)) leave();
  });

  return {
    show(slide: Fields, editable: boolean) {
      const id = stringValue(slide.id);
      if (!id) return;
      const paragraphs = slideNoteParagraphs(slide);
      if (active?.id !== id) {
        leave();
        active = drafts.get(id) ?? newDraft(id, paragraphs, editable);
        editor.value = active.text;
        pane.dataset.slide = id;
        redraw();
      } else if (!drafts.has(id) && !sameNoteParagraphs(active.expected, paragraphs)) {
        active = newDraft(id, paragraphs, editable);
        editor.value = active.text;
        redraw();
      }
      active.editable = editable;
      editor.readOnly = !editable;
    },
    flush,
  };
}

export function slideNoteParagraphs(slide: Fields): string[] {
  const notes = object(slide.notes);
  const direct = records(notes.paragraphs);
  const shapes = records(notes.elements);
  const body = shapes.find(shape => object(shape.placeholder).type === 'body' && shape.textBody)
    ?? shapes.find(shape => shape.textBody);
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
