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
import { omitUndefined, optionalField, itemAt, numeric as number, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { locateDocumentMatch, selectMatch } from '@mokrew/document/ui/document-search';
import type { SlideEditorCursor } from './slide-editor-host.js';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { SlideTextAddress } from './slide-text-drafts.js';

type SlideFindAddress = SlideTextAddress & { query: string; revision: number; paragraph?: number; offset: number; length: number };
type SearchResult = { document: { id: string; revision: number }; content: Fields };

export function createSlideSearch(context: SlideEditorCursor) {
  const { app, documentRoot, lifetime } = context;
  const local = (caption: Caption) => officeLabel(app, caption);
  const editable = () => !lifetime.aborted && context.document?.mode === 'edit';
  let foundSlideText: SlideFindAddress | undefined;
  let slideFindCycle: { query: string; page?: number; index: number; revision: number; id: string } | undefined;
  let clearSlideFind: (() => void) | undefined;
  let searchTick = 0;

  lifetime.addEventListener('abort', () => clearSlideFind?.(), { once: true });
  documentRoot.addEventListener('keydown', event => {
    if (event.key !== 'Escape' || event.defaultPrevented || event.isComposing || !clearSlideFind) return;
    foundSlideText = undefined;
    clearSlideFind();
    event.preventDefault();
    event.stopPropagation();
  }, { capture: true, signal: lifetime });

  function exposeSlideMatch(shape: HTMLElement, target: HTMLElement, segment: HTMLElement): () => void {
    const restore: (() => void)[] = [];
    const set = (node: HTMLElement, name: string, value: string | null) => {
      const original = node.getAttribute(name);
      if (original === value) return;
      const update = (next: string | null) => next === null ? node.removeAttribute(name) : node.setAttribute(name, next);
      restore.push(() => update(original));
      update(value);
    };
    // The reader usually announces a group as one object. Expose its matched child only while it has focus.
    for (let owner: HTMLElement | null = shape; owner; owner = owner.parentElement?.closest<HTMLElement>('.office-slide-group') ?? null) {
      if (owner.getAttribute('aria-hidden') === 'true') set(owner, 'aria-hidden', null);
      if (owner.classList.contains('office-slide-group') && owner.getAttribute('role') === 'img') set(owner, 'role', 'group');
    }
    if (target === shape && !target.hasAttribute('role')) {
      set(target, 'role', 'group');
      if (!target.hasAttribute('aria-label')) set(target, 'aria-label', segment.textContent?.trim() || null);
    }
    return () => restore.reverse().forEach(reset => reset());
  }
  async function locateSlideMatch(hit: Fields, query: string): Promise<void> {
    clearSlideFind?.();
    foundSlideText = undefined;
    const serial = searchTick;
    const { document, signal } = context;
    const page = number(hit.page);
    context.openPage(page);
    const pageChoice = context.pageChoice;
    const active = () => serial === searchTick && !signal?.aborted && !lifetime.aborted && context.document?.id === document?.id
      && context.document?.revision === document?.revision && context.pageChoice === pageChoice && context.page === page;
    const source = hit.inherited ? 'inherited' : 'slide';
    const selector = `[data-document-page="${page}"] [data-slide-text-object="${source}:${CSS.escape(text(hit.shape))}"]`;
    const cellId = text(hit.cell);
    const textSelector = cellId ? selector + ' [data-slide-cell="' + CSS.escape(cellId) + '"]'
      : selector + ' > .slide-text-box' + (typeof hit.paragraph === 'number' ? ` [data-slide-paragraph="${hit.paragraph}"]` : '');
    const range = await locateDocumentMatch(documentRoot, textSelector, query, active,
      { offset: number(hit.offset), length: number(hit.length) });
    if (!active()) return;
    const shape = documentRoot.querySelector<HTMLElement>(selector);
    const segment = documentRoot.querySelector<HTMLElement>(textSelector);
    if (!shape || !segment) return;
    const target = cellId ? segment : shape;
    target.classList.add('slide-search-target');
    if (document?.mode === 'edit' && shape.dataset.slideShape) context.selectShape(shape, cellId || undefined);
    const temporaryTabIndex = !target.hasAttribute('tabindex');
    if (temporaryTabIndex) target.tabIndex = -1;
    const restoreAccessibility = exposeSlideMatch(shape, target, segment);
    target.focus({ preventScroll: true });
    if (range) selectMatch(range);
    else target.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    if (range && source === 'slide' && document?.mode === 'edit' && shape.dataset.slideShape
      && (cellId || typeof hit.paragraph === 'number')) {
      foundSlideText = { query, revision: document.revision, slideId: context.slideId, shapeId: shape.dataset.slideShape,
        ...(cellId ? { cellId } : { paragraph: number(hit.paragraph) }), offset: number(hit.offset), length: number(hit.length) };
    }
    const match = range?.cloneRange();
    const clear = () => {
      if (clearSlideFind !== clear) return;
      clearSlideFind = undefined;
      target.removeEventListener('blur', clear);
      target.classList.remove('slide-search-target');
      if (temporaryTabIndex) target.removeAttribute('tabindex');
      restoreAccessibility();
      const selection = target.ownerDocument.getSelection();
      const current = selection?.rangeCount === 1 ? selection.getRangeAt(0) : undefined;
      if (current && match && current.startContainer === match.startContainer && current.startOffset === match.startOffset
        && current.endContainer === match.endContainer && current.endOffset === match.endOffset) selection?.removeAllRanges();
    };
    clearSlideFind = clear;
    target.addEventListener('blur', clear, { once: true });
  }
  function showSlideReplacement(anchor: HTMLElement): void {
    if (!editable()) return;
    const current = foundSlideText;
    const valid = (match: SlideFindAddress | undefined): match is SlideFindAddress => Boolean(match && match === foundSlideText
      && editable() && context.document?.revision === match.revision && context.slideId === match.slideId
      && context.shapes.length === 1 && context.shapes[0] === match.shapeId && context.cell === match.cellId);
    const match = valid(current) ? current : undefined;
    app.form(anchor, [
      { id: 'search', label: app.tr('find'), value: match?.query ?? '' },
      { id: 'replacement', label: app.tr('replaceWith') },
      ...(match ? [{ id: 'scope', label: local(['替换范围', 'Replacement scope']), value: 'current', options: [
        { value: 'current', label: local(['当前匹配', 'Current match']) },
        { value: 'all', label: local(['全部匹配', 'All matches']) },
      ] }] : []),
    ], async ({ search = '', replacement = '', scope: replaceScope }) => {
      if (!search) return;
      await context.flush();
      if (!editable()) return;
      if (replaceScope !== 'current') {
        await context.edit({ kind: 'presentation.replaceText', search, replacement });
        return;
      }
      if (!valid(match) || match.query !== search) {
        throw new Error(local(['查找结果已更改，请重新选择。', 'The search result changed. Choose it again.']));
      }
      const { slideId, shapeId, cellId, paragraph, offset, length } = match;
      await context.edit({ kind: 'presentation.replaceTextMatch', search, replacement, ...omitUndefined({ slideId, shapeId, cellId, paragraph, offset, length }) });
    });
  }

  function matchesVersion(result: SearchResult): boolean {
    const view = context.document;
    return !!view && view.id === result.document.id && view.revision === result.document.revision
      && context.snapshotRevision === result.content.revision
      && documentRoot.dataset.currentDocumentRevision === String(view.revision);
  }

  async function search(query: string, page?: number, anchor?: HTMLElement, backwards = false): Promise<void> {
    if (!query || lifetime.aborted) return;
    const serial = ++searchTick;
    const { signal } = context;
    const current = () => serial === searchTick && !lifetime.aborted && !signal?.aborted;
    const found = await context.read({ view: 'search', query, ...(page ? { page } : {}) }, signal);
    if (!current()) return;
    if (!matchesVersion(found)) {
      if (found.document.id !== context.document?.id || found.document.revision <= context.document.revision) return;
      await context.reload();
      if (serial !== searchTick || lifetime.aborted || (anchor && !anchor.isConnected) || !matchesVersion(found)) return;
      return search(query, page, anchor, backwards);
    }
    const matches = list(found.content.matches);
    if (!matches.length) { app.alert(app.tr('noMatch')); return }
    const choose = (index: number) => {
      if (!current() || !matchesVersion(found)) return;
      slideFindCycle = { query, ...optionalField('page', page), index, revision: found.document.revision, id: found.document.id };
      context.found(query);
      return locateSlideMatch(itemAt(matches, index), query);
    };
    if (!anchor) {
      const previous = slideFindCycle;
      const same = previous && previous.query === query && previous.page === page && previous.id === found.document.id
        && previous.revision === found.document.revision;
      const position = same ? previous.index + (backwards ? -1 : 1) : backwards ? -1 : 0;
      return choose((position + matches.length) % matches.length);
    }
    app.popups.menu(anchor, matches.map((hit, index) => ({
      label: text(hit.name) || text(hit.slide) || app.tr('page') + ' ' + number(hit.page),
      shortcut: number(hit.page) + ' · ' + text(hit.excerpt),
      run: () => app.act(async () => { await choose(index) }),
    })), { caption: local(['查找结果', 'Find results']) });
  }

  function prompt(anchor: HTMLElement, field: HTMLInputElement) {
    app.form(anchor, [{ id: 'query', label: app.tr('find'), value: field.value },
      ...(editable() ? [{ id: 'queryMode', label: local(['查找范围', 'Look in']), options: [
        { value: 'slide', label: local(['当前幻灯片', 'Current slide']) },
        { value: 'all', label: local(['全部幻灯片', 'All slides']) },
      ] }] : [])], async ({ query, queryMode }) => {
      if (!query?.trim()) return;
      field.value = query;
      await search(query.trim(), queryMode === 'slide' ? context.page : undefined, anchor);
    });
  }

  return {
    prompt,
    show: (anchor: HTMLElement, query: string, page?: number) => search(query, page, anchor),
    next(query: string, backwards = false) {
      const cycle = slideFindCycle;
      const page = cycle?.query === query && cycle.id === context.document?.id && cycle.page === context.page ? cycle.page : undefined;
      return search(query, page, undefined, backwards);
    },
    replace: showSlideReplacement,
    clear: () => clearSlideFind?.(),
    forget() { foundSlideText = undefined },
  };
}
