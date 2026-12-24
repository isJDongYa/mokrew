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
import { reader, list, shape, text, flag, optional } from '@mokrew/contracts/response-checks';
import type { CharacterReplacement } from './slide-command.js';
import { stringValue, itemAt, isList, object, records } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import { slideClipboardInsertion, slideClipboardTextMarkup } from './slide-clipboard-text.js';
import type { SlideClipboardText, SlidePasteMode } from './slide-clipboard-text.js';

export type SlideTextOffsets = { start: number; end: number };
export type SlideTextEntry = SlideTextOffsets & { insert?: string };

const runText = (run: Fields) => typeof run.text === 'string' ? run.text : '';
const paragraphRuns = (paragraph: Fields) => records(paragraph.runs);
const paragraphText = (paragraph: Fields) => paragraphRuns(paragraph).map(runText).join('');
const bodyText = (paragraphs: Fields[]) => paragraphs.map(paragraphText).join('\n');
const graphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' });
const typingGroupInterval = 750;

export const slideRunIsProtected = (run: Fields): boolean => Boolean(run.math || run.break || run.field || run.fieldId
  || run.fieldType || run.href || run.hyperlink || run.action || run.clickAction || run.hoverAction);

export function slideListIndent(paragraph: Fields, increase: boolean) {
  const level = typeof paragraph.level === 'number' ? paragraph.level : 0;
  const next = level + (increase ? 1 : -1);
  if (next < 0 || next > 8) return;
  const margin = typeof paragraph.marginLeft === 'number' ? paragraph.marginLeft : 20 + 18 * level;
  return { level: next, marginLeft: Math.max(0,margin + (increase ? 18 : -18)) };
}

export function slideTextNeedsNativeEdit(paragraphs: Fields[]): boolean {
  return paragraphs.some(paragraph => object(paragraph.bullet).kind === 'picture' || records(paragraph.runs).some(run=>!run.break&&slideRunIsProtected(run)));
}

function patchRun(run: Fields, style: Fields): Fields {
  const result = { ...run, ...style };
  if (style.fontFamily !== undefined) delete result.resolvedFontFamily;
  if (style.color !== undefined && style.textPaint === undefined) result.textPaint = { kind: 'solid', color: style.color };
  return result;
}

export function slideEditableParagraphs(paragraphs: Fields[], value: string): Fields[] {
  if (!paragraphs.length) return [{ runs: [{ text: value }] }];
  return paragraphs.map(paragraph => {
    if (isList(paragraph.runs) && paragraph.runs.length) return paragraph;
    return { ...paragraph, runs: [{ ...object(paragraph.endParagraphRunProperties), text: runText(paragraph) }] };
  });
}

const readTextParagraphs = reader(list(shape({ runs: list(shape({
  text, break: optional(flag), fontFamily: optional(text),
})) })), 'PPTX text paragraphs');

export function slideAuthoredParagraphs(paragraphs: Fields[]) {
  return readTextParagraphs(paragraphs.map(paragraph => {
    const bullet = object(paragraph.bullet);
    return bullet?.kind === 'number' && bullet.explicitStart === undefined
      ? { ...paragraph, bullet: { ...bullet, startAt: undefined } } : paragraph;
  }));
}

function locateParagraphs(paragraphs: Fields[]) {
  let offset = 0;
  return paragraphs.map((paragraph, index) => {
    const start = offset;
    const end = start + paragraphText(paragraph).length;
    offset = end + 1;
    return { paragraph, index, start, end };
  });
}

export function copySlideTextRange(paragraphs: Fields[], range: SlideTextOffsets, document: Document, inherited?: Fields): SlideClipboardText {
  const plain = bodyText(paragraphs).slice(range.start, range.end);
  if (!plain) return { plain };
  const lines = locateParagraphs(paragraphs).filter(line => range.start <= line.end && range.end >= line.start);
  const html = slideClipboardTextMarkup(lines.map(({ paragraph, start }) => {
    let offset = start;
    return paragraphRuns(paragraph).flatMap(run => {
      const value = runText(run);
      const text = value.slice(Math.max(0, range.start - offset), Math.max(0, range.end - offset));
      offset += value.length;
      return text ? [{ ...slideRunFormat(paragraph, run, inherited), text }] : [];
    });
  }), document);
  return { plain, html };
}

export function formatSlideTextSelection(paragraphs: Fields[], style: Fields | undefined, range?: SlideTextOffsets): Fields[] {
  return locateParagraphs(paragraphs).map(({ paragraph, start, end }) => {
    if (range && (start >= range.end || end <= range.start)) return paragraph;
    let offset = start;
    const runs = paragraphRuns(paragraph).flatMap(run => {
      const text = runText(run);
      const left = range ? Math.max(0, range.start - offset) : 0;
      const right = range ? Math.min(text.length, range.end - offset) : text.length;
      offset += text.length;
      if (left >= right || slideRunIsProtected(run)) return [run];
      const selected = { ...run, text: text.slice(left, right) };
      return [
        ...(left ? [{ ...run, text: text.slice(0, left) }] : []),
        style ? patchRun(selected, style) : { text: selected.text },
        ...(right < text.length ? [{ ...run, text: text.slice(right) }] : []),
      ];
    });
    return { ...paragraph, runs };
  });
}

function locateRun(paragraph: Fields, offset: number) {
  const runs = paragraphRuns(paragraph);
  let start = 0;
  const index = runs.findIndex(run => {
    const end = start + runText(run).length;
    if (end >= offset) return true;
    start = end;
    return false;
  });
  return { index, start, run: runs[index] ?? {} };
}

// A break owns character properties but is not a text container. At the
// paragraph boundary prefer the explicit insertion style; otherwise keep
// the adjacent run. Never turn a following keystroke into another break.
function insertionRun(paragraph:Fields,run:Fields,atEnd:boolean) {
  const copy={...run};
  if(copy.break){delete copy.break;delete copy.id;delete copy.text}
  const end=atEnd?object(paragraph.endParagraphRunProperties):{};
  return Object.keys(end).length?patchRun(copy,end):copy;
}

function slideRunFormat(paragraph: Fields, run: Fields, inherited?: Fields): Fields {
  const defaults = { ...inherited, ...object(paragraph.defaultRunProperties) };
  const authored = { ...run, ...object(run.format), ...object(run.style) };
  const family = authored.resolvedFontFamily ?? authored.fontFamily ?? authored.typeface ?? object(authored.font).latin
    ?? defaults.resolvedFontFamily ?? defaults.fontFamily;
  return { ...defaults, ...authored, resolvedFontFamily: family };
}

export function slideTextFormats(paragraphs: Fields[], range?: SlideTextOffsets, inherited?: Fields): Fields[] {
  if (!paragraphs.length) return [];
  const lines = locateParagraphs(slideEditableParagraphs(paragraphs, ''));
  const caret = range?.start ?? 0;
  const line = lines.find(line => caret <= line.end) ?? lines.at(-1);
  if (!line) return [];
  const insertion = () => slideRunFormat(line.paragraph,
    insertionRun(line.paragraph,locateRun(line.paragraph,caret-line.start).run,caret===line.end),inherited);
  if (range && range.start === range.end) return [insertion()];
  const formats = lines.flatMap(({ paragraph, start }) => {
    let offset = start;
    return paragraphRuns(paragraph).flatMap(run => {
      const from = offset;
      offset += runText(run).length;
      return from < offset && !run.break && !run.math && (!range || from < range.end && offset > range.start)
        ? [slideRunFormat(paragraph, run, inherited)] : [];
    });
  });
  return formats.length ? formats : [insertion()];
}

function replaceText(paragraphs: Fields[], range: SlideTextOffsets, value: string, style?: Fields, pasted?: Fields[][]): Fields[] {
  const lines = locateParagraphs(paragraphs);
  const first = lines.find(line => range.start <= line.end);
  const last = lines.find(line => range.end <= line.end);
  if (!first || !last) return paragraphs;
  const left = range.start - first.start;
  const right = range.end - last.start;
  const firstRuns = paragraphRuns(first.paragraph);
  const lastRuns = paragraphRuns(last.paragraph);
  const { index: source, start, run: template } = locateRun(first.paragraph, left);
  const inserted = value.split('\n');
  const soft=value==='\v'&&!pasted;
  const base=insertionRun(first.paragraph,template,range.start===range.end&&range.start===first.end);
  const insertionFormat=style?patchRun(base,style):base;
  const changesStyle=template.break||Object.entries(insertionFormat).some(([key,item])=>
    !Object.is(template[key],item)&&JSON.stringify(template[key])!==JSON.stringify(item));
  if (!pasted && !soft && !changesStyle && first === last && inserted.length === 1 && right <= start + runText(template).length) {
    const content = runText(template);
    const runs = [...firstRuns];
    runs[source] = { ...template, text: content.slice(0, left - start) + value + content.slice(right - start) };
    return paragraphs.map((paragraph, index) => index === first.index ? { ...paragraph, runs } : paragraph);
  }
  const sliceRuns = (runs: Fields[], offset: number, prefix: boolean) => {
    let cursor = 0;
    return runs.flatMap(run => {
      const content = runText(run);
      const local = offset - cursor;
      cursor += content.length;
      const text = prefix ? content.slice(0, Math.max(0, local)) : content.slice(Math.max(0, local));
      return !text ? [] : [text === content ? run : { ...run, text }];
    });
  };
  const prefix = sliceRuns(firstRuns, left, true);
  const suffix = sliceRuns(lastRuns, right, false);
  const changed = inserted.map((text, index) => {
    const isFirst = index === 0;
    const isLast = index === inserted.length - 1;
    const additions = soft ? [{...insertionFormat,break:true,text:'\n'}] : pasted ? itemAt(pasted, index).map(run => patchRun(insertionFormat, run)) : text ? [{ ...insertionFormat, text }] : [];
    const runs = [...(isFirst ? prefix : []), ...additions,
      ...(isLast ? suffix : [])];
    const base = !isFirst && isLast ? last.paragraph : first.paragraph;
    const bullet = object(base.bullet);
    const continues = !isFirst && (!isLast || first === last) && bullet?.kind === 'number';
    return { ...base, ...(continues ? { bullet: { ...bullet, explicitStart: undefined, startAt: undefined } } : {}),
      runs: runs.length ? runs : [{ ...insertionFormat, text: '' }] };
  });
  return [...paragraphs.slice(0, first.index), ...changed, ...paragraphs.slice(last.index + 1)];
}

function writableRuns(paragraphs: Fields[], range: SlideTextOffsets) {
  const line = locateParagraphs(paragraphs).find(line => range.start >= line.start && range.end <= line.end);
  if (!line) return undefined;
  const collapsed = range.start === range.end;
  let offset = line.start;
  const runs = paragraphRuns(line.paragraph);
  const matches = runs.flatMap((run, index) => {
    const start = offset;
    const end = start + runText(run).length;
    offset = end;
    const selected = collapsed ? !slideRunIsProtected(run) && range.start >= start && range.start <= end
      : range.start < end && range.end > start;
    return selected ? [{ start, run, index }] : [];
  });
  if (!matches.length || matches.some(({ run }) => slideRunIsProtected(run))) return undefined;
  return { line, runs, selected: collapsed ? matches.slice(0, 1) : matches };
}

// A field at the paragraph end has no writable run on its right.
// Keep the field intact and create the following run only when text arrives.
function typeAfterField(paragraphs: Fields[], range: SlideTextOffsets, value: string) {
  if (!value || range.start !== range.end || /[\p{Cc}]/u.test(value)) return paragraphs;
  const line = locateParagraphs(paragraphs).find(row => row.end === range.start);
  const runs = line && paragraphRuns(line.paragraph);
  const last = runs?.at(-1);
  if (!line || !runs || !last?.fieldId || (last.fieldType !== 'slidenum' && last.fieldType !== 'datetime1')
      || last.hyperlink || last.href || last.action || last.clickAction || last.hoverAction) return paragraphs;
  const { field, fieldId, fieldType, id, ...style } = last;
  return paragraphs.map((paragraph, index) => index === line.index
    ? { ...paragraph, runs: [...runs, { ...style, text: value }] } : paragraph);
}

function replacePlainCharacters(paragraphs: Fields[], range: SlideTextOffsets, value: string): Fields[] {
  const target = writableRuns(paragraphs, range);
  if (!target || /[\n\v]/u.test(value)) return paragraphs;
  const runs = [...target.runs];
  for (const [index, { start, run, index: runIndex }] of target.selected.entries()) {
    const old = runText(run);
    const left = Math.max(0, range.start - start);
    const right = Math.max(0, range.end - start);
    const text = old.slice(0, left) + (index === 0 ? value : '') + old.slice(right);
    if (text !== old) runs[runIndex] = { ...run, text };
  }
  if (runs.every((run, index) => run === target.runs[index])) return paragraphs;
  return paragraphs.map((paragraph, index) => index === target.line.index ? { ...paragraph, runs } : paragraph);
}

export function replaceSlideText(paragraphs: Fields[], range: SlideTextOffsets, value: string, protectedRuns: boolean, style?: Fields,
  pasted?: Fields[][]): Fields[] {
  if (range.start < 0 || range.end < range.start || range.end > bodyText(paragraphs).length) return paragraphs;
  return protectedRuns ? replacePlainCharacters(paragraphs, range, value) : replaceText(paragraphs, range, value, style, pasted);
}

// Keep XML character properties, language-specific fonts and inherited
// paragraph defaults when editing only the contents of existing text runs.
export function sameSlideTextFormatting(original: Fields[], updated: Fields[]): boolean {
  if (original.length !== updated.length || !original.length) return false;
  const withoutText = (run: Fields) => ({ ...run, text: undefined });
  return original.every((paragraph, i) => {
    const next = itemAt(updated, i);
    if (paragraph === next) return true;
    const left = paragraphRuns(paragraph), right = paragraphRuns(next);
    if (!left.length || left.length !== right.length ||
        left.some((r, index) => typeof r.text !== 'string' || typeof right[index]?.text !== 'string' ||
          /[\r\n]/u.test(String(right[index]?.text)))) return false;
    return JSON.stringify({ ...paragraph, runs: left.map(withoutText) }) === JSON.stringify({ ...next, runs: right.map(withoutText) });
  });
}

export function slideCharacterEdits(original: Fields[], updated: Fields[]) {
  return original.flatMap((paragraph, paragraphIndex) => {
    let runIndex = -1;
    const runs = paragraphRuns(paragraph), next = paragraphRuns(itemAt(updated, paragraphIndex));
    const changes: CharacterReplacement[] = runs.flatMap((run, index) => {
      if (run.math) return [];
      runIndex++;
      const expected = runText(run);
      const text = runText(itemAt(next, index));
      return text === expected ? [] : [{ paragraphIndex, runIndex, expected, text }];
    });
    const last = runs.at(-1), appended = next[runs.length];
    if (last?.fieldId && appended && runText(appended)) {
      changes.push({ paragraphIndex, runIndex, expected: runText(last), afterField: stringValue(last.fieldId), text: runText(appended) });
    }
    return changes;
  });
}

function slideRuns(root: HTMLElement) {
  return [...root.querySelectorAll<HTMLElement>('[data-slide-text-offset]')];
}

function editorOffset(root: HTMLElement, node: Node, offset: number): number | undefined {
  if (!root.contains(node)) return undefined;
  const boundary = root.ownerDocument.createRange();
  boundary.setStart(node, offset);
  boundary.collapse(true);
  let end = 0;
  for (const span of slideRuns(root)) {
    const start = Number(span.dataset.slideTextOffset);
    end = start + Number(span.dataset.slideTextLength);
    if (span.contains(node)) {
      boundary.setStart(span, 0);
      const length = boundary.toString().length;
      const displayed = span.textContent?.length ?? 0;
      if (span.hasAttribute('data-slide-text-protected') && displayed !== end - start) return length < displayed / 2 ? start : end;
      return start + Math.min(end - start, length);
    }
    if (boundary.comparePoint(span, 0) >= 0) return start;
  }
  return end;
}

export function slideInlineSelection(root: HTMLElement, range?: AbstractRange): SlideTextOffsets | undefined {
  const selection = root.ownerDocument.getSelection();
  const selected = range ?? (selection?.rangeCount ? selection.getRangeAt(0) : undefined);
  if (!selected) return undefined;
  const start = editorOffset(root, selected.startContainer, selected.startOffset);
  const end = editorOffset(root, selected.endContainer, selected.endOffset);
  if (start !== undefined && end !== undefined) return { start, end };
  return undefined;
}

export function setSlideInlineSelection(root: HTMLElement, offsets: SlideTextOffsets): void {
  const runs = slideRuns(root);
  const point = (offset: number): [Node, number] => {
    const span = runs.find(run => run.childNodes.length && Number(run.dataset.slideTextOffset) + Number(run.dataset.slideTextLength) >= offset);
    if (!span) return [root, root.childNodes.length];
    if (span.hasAttribute('data-slide-text-protected') && span.parentNode) {
      const index = [...span.parentNode.childNodes].indexOf(span);
      return [span.parentNode, index + Number(offset > Number(span.dataset.slideTextOffset))];
    }
    const text = root.ownerDocument.createTreeWalker(span, NodeFilter.SHOW_TEXT);
    let remaining = Math.max(0, offset - Number(span.dataset.slideTextOffset));
    for (let node = text.nextNode(); node instanceof Text; node = text.nextNode()) {
      if (remaining <= node.length) return [node, remaining];
      remaining -= node.length;
    }
    return [span, 0];
  };
  const [start, left] = point(offsets.start);
  const [end, right] = point(offsets.end);
  root.ownerDocument.getSelection()?.setBaseAndExtent(start, left, end, right);
}

export type SlideInlineEditor = {
  root: HTMLElement;
  value(): string;
  paragraphs(): Fields[];
  selection(): SlideTextOffsets;
  syncSelection(): void;
  currentFormat(): Fields | undefined;
  selectedFormats(): Fields[];
  composing(): boolean;
  hasDraft(): boolean;
  formatInsertion(style: Fields, range: SlideTextOffsets): void;
  formatSelection(style: Fields | undefined, range: SlideTextOffsets): void;
  previewSelection(style: Fields | undefined, range: SlideTextOffsets): void;
  formatParagraphs(properties: Fields, range: SlideTextOffsets): void;
  replace(value: string, range?: SlideTextOffsets): void;
  copy(range?: SlideTextOffsets): SlideClipboardText;
  paste(source: SlideClipboardText, mode?: SlidePasteMode, range?: SlideTextOffsets): void;
  finish(): Promise<void> | undefined;
  retainDraft(): void;
};

export type SlideInlineDraft = { paragraphs: Fields[]; selection: SlideTextOffsets };

type Options = {
  root: HTMLElement;
  owner: HTMLElement;
  label: string;
  paragraphs: Fields[];
  inheritedFormat?: Fields;
  initial?: SlideTextEntry;
  recovery?: SlideInlineDraft;
  signal?: AbortSignal;
  protectedRuns?: boolean;
  render(paragraphs: Fields[]): void;
  commit(draft: SlideInlineDraft): Promise<void>;
  retainDraft(draft: SlideInlineDraft): void;
  shouldCommit?(draft: SlideInlineDraft): boolean;
  onError(error: unknown): void;
  onDiscard?(): void;
  select?(range: SlideTextOffsets, showToolbar?: boolean): void;
  close?(cancelled: boolean): void;
  retainFocus?(target: EventTarget | null): boolean;
  nextCell?(backward: boolean): (() => void) | undefined;
  pasteChoices?(mode: SlidePasteMode, change: (mode: SlidePasteMode) => void): () => void;
};

export function editSlideInline(options: Options): SlideInlineEditor | undefined {
  const { root, owner, initial, paragraphs } = options;
  if (root.hasAttribute('data-slide-inline-editor') || root.hasAttribute('data-slide-text-committing') || options.signal?.aborted) return;
  const lifetime = new AbortController();
  const events = { signal: lifetime.signal };
  let draft = options.recovery?.paragraphs ?? paragraphs;
  let selected = { start: -1, end: -1 };
  let focusTransferred = false;
  let composition: SlideTextOffsets | undefined;
  let insertion: { position: number; style: Fields } | undefined;
  let typing: { end: number; at: number } | undefined;
  const undo: { draft: Fields[]; selection: SlideTextOffsets }[] = [];
  const redo: typeof undo = [];
  let pasteResult: { end: number; dismiss?: () => void } | undefined;
  const role = root.getAttribute('role');
  const label = root.getAttribute('aria-label');
  root.contentEditable = 'plaintext-only';
  root.dataset.slideInlineEditor = '';
  root.setAttribute('aria-label', options.label);
  root.setAttribute('role', 'textbox');
  root.setAttribute('aria-multiline', 'true');
  root.setAttribute('aria-keyshortcuts', 'Control+Enter Meta+Enter Escape');

  function closePaste(): void {
    pasteResult?.dismiss?.();
    pasteResult = undefined;
  }
  function remember(range = slideInlineSelection(root), showToolbar = true): void {
    if (!range || composition || range.start === selected.start && range.end === selected.end) return;
    if (pasteResult && (range.start !== pasteResult.end || range.end !== pasteResult.end)) closePaste();
    if (insertion && (range.start !== range.end || range.end !== insertion.position)) insertion = undefined;
    if (typing && (range.start !== range.end || range.end !== typing.end)) typing = undefined;
    selected = range;
    options.select?.(range, showToolbar);
  }
  function refresh(range: SlideTextOffsets, showToolbar = true): void {
    options.render(draft);
    setSlideInlineSelection(root, range);
    remember(range, showToolbar);
  }
  function replace(value: string, range = slideInlineSelection(root) ?? selected, typed = false): void {
    value = value.replace(/\r\n?/gu, '\n');
    if (range.start === range.end && !value) return;
    const style = range.start === range.end && range.start === insertion?.position ? insertion.style : undefined;
    let next = replaceSlideText(draft, range, value, options.protectedRuns === true, style);
    if (next === draft && options.protectedRuns && !options.nextCell) next = typeAfterField(draft, range, value);
    if (next === draft) return;
    closePaste();
    const contiguous = typed && range.start === range.end && !/\s/u.test(value);
    const at = performance.now();
    if (!contiguous || !typing || range.start !== typing.end || at - typing.at > typingGroupInterval) {
      undo.push({ draft, selection: range });
    }
    redo.length = 0;
    draft = next;
    const end = range.start + value.length;
    typing = contiguous ? { end, at } : undefined;
    insertion = style ? { position: end, style } : undefined;
    refresh({ start: end, end });
  }
  function copy(range = selection()): SlideClipboardText {
    return copySlideTextRange(draft, range, root.ownerDocument, options.inheritedFormat);
  }
  function selection(): SlideTextOffsets {
    return focusTransferred ? selected : slideInlineSelection(root) ?? selected;
  }
  function paste(source: SlideClipboardText, mode: SlidePasteMode = 'source', range = selection()): void {
    if (composition || lifetime.signal.aborted) return;
    const base = draft;
    const style = range.start === range.end && range.start === insertion?.position ? insertion.style : undefined;
    const protectedRuns = options.protectedRuns === true;
    const inserted = slideClipboardInsertion(source, 'source');
    const result = { end: range.start };
    const change = (choice: SlidePasteMode) => {
      const { value, paragraphs } = choice === 'source' && !protectedRuns ? inserted
        : slideClipboardInsertion(source, protectedRuns ? 'plain' : choice);
      if (!value) return false;
      const next = replaceSlideText(base, range, value, protectedRuns, style, paragraphs);
      if (next === base) return false;
      draft = next;
      result.end = range.start + value.length;
      return true;
    };
    if (!change(mode)) return;
    closePaste();
    undo.push({ draft: base, selection: range });
    redo.length = 0;
    typing = undefined;
    insertion = undefined;
    pasteResult = result;
    refresh({ start: result.end, end: result.end });
    if (inserted.paragraphs && !protectedRuns && options.pasteChoices) {
      pasteResult.dismiss = options.pasteChoices(mode, nextMode => {
        if (pasteResult !== result || !change(nextMode)) return;
        root.focus({ preventScroll: true });
        refresh({ start: result.end, end: result.end });
      });
    }
  }
  function currentFormat(): Fields | undefined {
    if (options.protectedRuns) return undefined;
    const line = locateParagraphs(draft).find(line => selected.start <= line.end);
    if (!line) return {};
    const { run } = locateRun(line.paragraph, selected.start - line.start);
    const format = slideRunFormat(line.paragraph, run, options.inheritedFormat);
    return insertion ? patchRun(format, insertion.style) : format;
  }
  function formatInsertion(style: Fields, range: SlideTextOffsets): void {
    if (options.protectedRuns) return;
    closePaste();
    typing = undefined;
    insertion = { position: range.start, style: { ...insertion?.style, ...style } };
    root.focus({ preventScroll: true });
    setSlideInlineSelection(root, range);
    selected = range;
    options.select?.(range);
  }
  function applyDraftFormat(next: Fields[], range: SlideTextOffsets): void {
    closePaste();
    if (next.some((paragraph, index) => paragraph !== draft[index])) {
      undo.push({ draft, selection: range });
      redo.length = 0;
      draft = next;
    }
    typing = undefined;
    root.focus({ preventScroll: true });
    refresh(range);
  }
  function formatSelection(style: Fields | undefined, range: SlideTextOffsets): void {
    if (options.protectedRuns || composition || range.start >= range.end) return;
    insertion = undefined;
    applyDraftFormat(formatSlideTextSelection(draft, style, range), range);
  }
  function previewSelection(style: Fields | undefined, range: SlideTextOffsets): void {
    if (lifetime.signal.aborted || options.protectedRuns || composition || range.start >= range.end) return;
    options.render(style ? formatSlideTextSelection(draft, style, range) : draft);
    if (root.ownerDocument.activeElement === root) setSlideInlineSelection(root, range);
  }
  function formatParagraphs(properties: Fields, range: SlideTextOffsets): void {
    if (options.protectedRuns || composition) return;
    const bullet = object(properties.bullet);
    let first = true;
    const next = locateParagraphs(draft).map(({ paragraph, start, end }) => {
      const selected = range.start === range.end ? start <= range.start && range.start <= end
        : start < range.end && end >= range.start;
      if (!selected) return paragraph;
      const result = { ...paragraph, ...properties };
      if (bullet.kind === 'number' && typeof bullet.startAt === 'number') {
        result.bullet = { ...bullet, explicitStart: first ? bullet.startAt : undefined, startAt: first ? bullet.startAt : undefined };
      }
      first = false;
      return result;
    });
    applyDraftFormat(next, range);
  }
  function history(backward: boolean): void {
    closePaste();
    typing = undefined;
    const entry = (backward ? undo : redo).pop();
    if (!entry) return;
    (backward ? redo : undo).push({ draft, selection: selected });
    draft = entry.draft;
    // Undo restores a range for continued typing. Reopening the floating
    // toolbar here would consume the editor's next Escape.
    refresh(entry.selection, false);
  }
  function finish(reason: 'commit' | 'cancel' | 'retain' = 'commit'): Promise<void> | undefined {
    if (lifetime.signal.aborted) return;
    if (reason !== 'cancel' && !focusTransferred) remember();
    closePaste();
    lifetime.abort();
    root.removeAttribute('contenteditable');
    root.removeAttribute('data-slide-inline-editor');
    root.removeAttribute('data-slide-text-composing');
    root.removeAttribute('aria-multiline');
    root.removeAttribute('aria-keyshortcuts');
    if (role === null) root.removeAttribute('role'); else root.setAttribute('role', role);
    if (label === null) root.removeAttribute('aria-label'); else root.setAttribute('aria-label', label);
    if (slideInlineSelection(root)) root.ownerDocument.getSelection()?.removeAllRanges();
    const result = { paragraphs: draft, selection: selected };
    const changed = reason !== 'cancel' && draft !== paragraphs && owner.isConnected && (options.shouldCommit?.(result) ?? true);
    const writing = changed && reason === 'commit';
    options.render(writing ? draft : paragraphs);
    if (changed && reason === 'retain') options.retainDraft(result);
    if (writing) root.dataset.slideTextCommitting = '';
    const write = writing ? options.commit(result)
      .finally(() => root.removeAttribute('data-slide-text-committing')) : undefined;
    void write?.catch((error: unknown) => {
      if (root.isConnected) options.render(paragraphs);
      options.onError(error);
    });
    options.close?.(reason !== 'commit');
    return write;
  }

  function syncSelection(): void {
    if (!focusTransferred && root.ownerDocument.activeElement === root) remember();
  }
  root.ownerDocument.addEventListener('selectionchange', syncSelection, events);
  root.addEventListener('compositionstart', () => {
    typing = undefined;
    closePaste();
    composition = slideInlineSelection(root) ?? selected;
    root.dataset.slideTextComposing = '';
  }, events);
  root.addEventListener('input', () => {
    if (composition) root.dispatchEvent(new Event('slide-text-layout'));
  }, events);
  root.addEventListener('compositionend', event => {
    if (!composition) return;
    const range = composition;
    composition = undefined;
    root.removeAttribute('data-slide-text-composing');
    const before = draft;
    if (event.data) replace(event.data, range);
    if (before === draft) refresh(range);
  }, events);
  root.addEventListener('beforeinput', event => {
    if (!(event instanceof InputEvent) || composition || event.isComposing) return;
    event.preventDefault();
    const type = event.inputType;
    if (type === 'historyUndo' || type === 'historyRedo') { history(type === 'historyUndo'); return }
    const range = slideInlineSelection(root, event.getTargetRanges()[0]);
    if (!range) return;
    if (type === 'insertText' || type === 'insertReplacementText') {
      const value = event.data ?? event.dataTransfer?.getData('text/plain');
      if (value) replace(value, range, type === 'insertText');
    } else if (type === 'insertParagraph' || type === 'insertLineBreak') {
      replace(type==='insertLineBreak'?'\v':'\n',range);
    } else if (type.startsWith('delete')) {
      if (range.start === range.end && /(?:Backward|Forward)$/u.test(type)) {
        const backward = type.endsWith('Backward');
        const boundary = range.start - (backward ? 1 : 0);
        const segment = graphemes.segment(bodyText(draft)).containing(boundary);
        if (!segment) return;
        if (backward) range.start = segment.index;
        else range.end = segment.index + segment.segment.length;
      }
      replace('', range);
    }
  }, events);
  for (const type of ['copy', 'cut'] as const) root.addEventListener(type, event => {
    const range = selection();
    const { plain, html } = copy(range);
    if (!plain || !event.clipboardData || composition) return;
    event.preventDefault();
    event.stopPropagation();
    event.clipboardData.setData('text/plain', plain);
    if (html) event.clipboardData.setData('text/html', html);
    if (type === 'cut') replace('', range);
  }, events);
  root.addEventListener('paste', event => {
    event.preventDefault();
    event.stopPropagation();
    if (event.clipboardData) paste({ plain: event.clipboardData.getData('text/plain'),
      html: event.clipboardData.getData('text/html') });
  }, events);
  root.addEventListener('keydown', event => {
    if (event.isComposing || composition) return;
    const key = event.key.toLowerCase();
    if ((event.metaKey || event.ctrlKey) && !event.altKey && (key === 'z' || key === 'y')) {
      event.preventDefault();
      event.stopPropagation();
      history(key === 'z' && !event.shiftKey);
      return;
    }
    if (event.key === 'Tab' && !event.ctrlKey && !event.metaKey && !event.altKey) {
      if (!options.nextCell && !options.protectedRuns) {
        const range = selection();
        const lines = locateParagraphs(draft);
        const selected = lines.filter(({start,end})=>range.start === range.end ? start === range.start
          : start < range.end && end >= range.start);
        if (selected.length && selected.every(({paragraph})=>{
          const kind = object(paragraph.bullet).kind;
          return kind && kind !== 'none';
        })) {
          event.preventDefault();
          event.stopPropagation();
          const indices = new Set(selected);
          if (selected.every(({paragraph})=>slideListIndent(paragraph,!event.shiftKey))) {
            applyDraftFormat(lines.map(line=>indices.has(line)
              ? {...line.paragraph,...slideListIndent(line.paragraph,!event.shiftKey)} : line.paragraph),range);
          }
          return;
        }
      }
      const next = options.nextCell?.(event.shiftKey);
      if (!next && (options.nextCell || event.shiftKey)) return;
      event.preventDefault();
      event.stopPropagation();
      if (!next) { replace('\t'); return }
      const pending = finish();
      if (pending) void pending.then(next, () => {});
      else next();
      return;
    }
    if (event.key !== 'Escape' && event.key !== 'Enter') return;
    event.preventDefault();
    event.stopPropagation();
    if (event.key === 'Enter' && !event.ctrlKey && !event.metaKey) {
      replace(event.shiftKey?'\v':'\n');
      return;
    }
    const cancelled = event.key === 'Escape';
    if (cancelled) options.onDiscard?.();
    finish(cancelled ? 'cancel' : 'commit');
    owner.focus({ preventScroll: true });
  }, events);
  root.addEventListener('blur', event => {
    if (options.retainFocus?.(event.relatedTarget)) {
      remember();
      focusTransferred = true;
    }
    else finish();
  }, events);
  root.addEventListener('focus', () => {
    if (!focusTransferred) return;
    focusTransferred = false;
    setSlideInlineSelection(root, selected);
  }, events);
  options.signal?.addEventListener('abort', () => finish('cancel'), events);
  if (options.retainFocus) root.ownerDocument.addEventListener('focusin', event => {
    if (event.target instanceof Node && !root.contains(event.target) && !options.retainFocus?.(event.target)) finish();
  }, events);
  if (options.recovery) options.render(draft);
  root.focus({ preventScroll: true });
  const range = options.recovery?.selection ?? initial;
  const start = range?.start ?? bodyText(draft).length;
  const end = range?.end ?? start;
  setSlideInlineSelection(root, { start, end });
  if (initial?.insert !== undefined) replace(initial.insert, { start, end });
  // Reopening a saved range restores the ribbon without popping up the
  // formatting toolbar: the next Escape belongs to the inline editor.
  else remember({ start, end }, false);
  return { root, value: () => bodyText(draft), paragraphs: () => draft,
    selection, syncSelection, composing: () => composition !== undefined,
    hasDraft: () => composition !== undefined || draft !== paragraphs,
    currentFormat, selectedFormats: () => slideTextFormats(draft, selected, options.inheritedFormat),
    formatInsertion, formatSelection, previewSelection, formatParagraphs, replace, copy, paste, finish,
    retainDraft: () => { finish('retain') } };
}
