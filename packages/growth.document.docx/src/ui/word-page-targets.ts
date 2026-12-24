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
import { revealWordOutline } from './word-reading-tools.js';
import { markWordEditableRanges } from './word-format-controls.js';
import { wordPageWindow } from './word-page-window.js';
import { placeWordDrawingConnections } from './word-shape-connections.js';
import { retainedWordCells } from './word-table-selection.js';
import { wordFragmentEnd, wordFragmentStart, wordTextPoint } from './word/render/word-paragraph-flow.js';
import { optionalField, records as list, stringValue as text } from '@mokrew/contracts/field-values';
import { element } from '@mokrew/workbench/ui/elements';
import type { WordEditingContext, createWordEditing } from './word-editing.js';
import type { WordSelection } from './word-workbench.js';
import type { WordHistorySelection } from './word-paper-input.js';
import type { createWordComments } from './word-comments.js';
import type { createWordNavigation } from './word-navigation.js';
import type { createWordCopySelection } from './word-clipboard.js';
import type { wordGroupSelection } from './word-grouping.js';
import type { mountWordPages } from './word-pages.js';
import type { mountWordPaperTools } from './word-paper-tools.js';

type TargetLayout = {
  editable: boolean;
  flow: boolean;
  signal: AbortSignal;
  pages: HTMLElement[];
  pagesView?: ReturnType<typeof mountWordPages>;
  section?: string;
  nav: ReturnType<typeof createWordNavigation>;
  comments: ReturnType<typeof createWordComments>;
  copies: ReturnType<typeof createWordCopySelection>;
  tools: ReturnType<typeof mountWordPaperTools>;
  partial: boolean;
  read: Parameters<typeof wordPageWindow>[3];
  compose(surface: HTMLElement): HTMLElement[];
  pictureUrl: Parameters<ReturnType<typeof createWordNavigation>['mount']>[0]['pictureUrl'];
  noteTarget(link: HTMLAnchorElement): HTMLElement | undefined;
};

type RestoreTarget = {
  prior: WordSelection;
  grouping: ReturnType<typeof wordGroupSelection>;
  groupedObjects: string[];
  groupedMembers: string[];
  wordViewport?: { id: string; offset: number; top: number };
  restoreWordSelection: boolean;
};

export function mountWordPageTargets(context: WordEditingContext, wordEditing: ReturnType<typeof createWordEditing>, layout: TargetLayout) {
  const { app, host, documentRoot, model: word, selection: paperSelection, wordEditable, wordTarget } = context;
  const { wordNoteParagraphs, wordNodes } = context.paragraphs;
  const { pages, flow, editable, signal, pagesView, pictureUrl, noteTarget } = layout;
  const { typography } = context;
  const bodyParagraphs = new Map<string, HTMLElement[]>();
  for (const node of documentRoot.querySelectorAll<HTMLElement>('[data-paragraph]')) {
    const id = node.dataset.paragraph;
    if(!id)continue;
    if (node.closest('.word-page-notes') && !wordNoteParagraphs.has(id)) continue;
    const fragments = bodyParagraphs.get(id) ?? [];
    fragments.push(node);
    bodyParagraphs.set(id, fragments);
  }
  for (const fragments of bodyParagraphs.values()) {
    if (fragments.length > 1) fragments.sort((a, b) => wordFragmentStart(a) - wordFragmentStart(b));
  }
  layout.tools.mountRulers(pages, bodyParagraphs);
  const stream = !editable && !flow ? wordPageWindow(pages, documentRoot, typography, layout.read,
    app.tr('retryDocumentPage'), signal,
    // A review range can remain live while its page is out of view.
    // It keeps ownership of those endpoints until the review closes.
    layout.partial || list(word.comments).length||list(word.revisions).length ? undefined : {
      paragraphs:bodyParagraphs,
      compose:()=>{
        const surface=element('div','document-body office-print-measure');
        documentRoot.parentElement?.append(surface);
        const fonts=window.document.fonts;
        const inactive=(typography?.faces??[]).filter(face=>!fonts.has(face));
        try{return layout.compose(surface)}
        finally{
          surface.remove();
          for(const face of inactive)fonts.delete(face);
        }
      },
    }) : undefined;
  stream?.select(context.pagination.page);
  if (pages.some(page => page.querySelector('[data-word-connector]'))) void placeWordDrawingConnections(documentRoot, signal);
  const fragmentAt = (id: string, offset = 0, end = false, repeatedOnPage?: number) => {
    const fragments = bodyParagraphs.get(id);
    const repeated = repeatedOnPage && fragments?.filter(node => node.closest('[data-word-repeated-header]') && pageOf(node) === repeatedOnPage);
    const candidates = repeated && repeated.length ? repeated : fragments?.filter(node => !node.closest('[data-word-repeated-header]'));
    const result=candidates?.find((node,index) => {
      const boundary = wordFragmentEnd(node);
      const next = candidates[index+1];
      // Soft wraps share an offset. An explicit break consumes a character
      // so a caret immediately before it stays on the preceding fragment.
      return offset < boundary || offset === boundary && (end || !next || wordFragmentStart(next) > offset);
    }) ?? candidates?.at(-1);
    return result && stream ? stream.resolve(result) : result;
  };
  const pageOf = (node?: HTMLElement) => stream?.pageOf(node) ?? (Number(node?.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage) || 1);
  const place = (range: WordHistorySelection, reveal?: boolean) => {
    if(range.collected?.length){
      const restored=range.collected.flatMap(({start,end,backward,active})=>{
        const first=fragmentAt(start.paragraphId,start.offset,start.fragmentEnd,start.repeatedOnPage);
        const last=fragmentAt(end.paragraphId,end.offset,end.fragmentEnd??true,end.repeatedOnPage);
        if(!first||!last)return [];
        const a=wordTextPoint(first,start.offset,start.inlinePicture),b=wordTextPoint(last,end.offset,end.inlinePicture);
        const view=window.document.createRange();
        view.setStart(a.node,a.offset);
        view.setEnd(b.node,b.offset);
        return [{range:view,...optionalField('backward', backward),active}];
      });
      if(restored.length===range.collected.length)layout.copies.restore(restored,range.additive);
    }
    const collapsed = range.start.paragraphId === range.end.paragraphId && range.start.offset === range.end.offset;
    const firstFragment = fragmentAt(range.start.paragraphId, range.start.offset, range.start.fragmentEnd, range.start.repeatedOnPage);
    const lastFragment = collapsed ? firstFragment : fragmentAt(range.end.paragraphId, range.end.offset, range.end.fragmentEnd ?? true, range.end.repeatedOnPage);
    if (!firstFragment || !lastFragment) return false;
    const first = wordTextPoint(firstFragment, range.start.offset, range.start.inlinePicture);
    const last = wordTextPoint(lastFragment, range.end.offset, range.end.inlinePicture);
    const [anchor, focus] = range.backward ? [last, first] : [first, last];
    const owner = range.backward ? firstFragment : lastFragment;
    if (reveal) {
      stream?.holdRange(pageOf(firstFragment), pageOf(lastFragment));
      if (owner.closest<HTMLElement>('.office-page')?.hidden || !owner.isConnected) pagesView?.jump(pageOf(owner));
      else if (!firstFragment.isConnected || !lastFragment.isConnected) stream?.select(pageOf(owner));
      revealWordOutline(firstFragment, documentRoot);
      if (lastFragment !== firstFragment) revealWordOutline(lastFragment, documentRoot);
      if (editable) {
        const editor = owner.hasAttribute('data-word-paper-text') && documentRoot.isContentEditable ? documentRoot : owner;
        editor.focus({ preventScroll: true });
      }
    }
    const selection = window.getSelection();
    selection?.setBaseAndExtent(anchor.node, anchor.offset, focus.node, focus.offset);
    if (reveal) {
      const caret = window.document.createRange();
      caret.setStart(focus.node, focus.offset);
      caret.collapse(true);
      const rect = caret.getClientRects()[0] ?? owner.getBoundingClientRect();
      const viewport = documentRoot.getBoundingClientRect();
      const margin = 12;
      documentRoot.scrollBy({
        top: Math.min(0, rect.top - viewport.top - margin) + Math.max(0, rect.bottom - viewport.bottom + margin),
        left: Math.min(0, rect.left - viewport.left - margin) + Math.max(0, rect.right - viewport.right + margin),
      });
    }
    paperSelection.selectWord(owner, selection);
    return true;
  };
  const jumpToParagraph = (node: HTMLElement) => {
    pagesView?.jump(pageOf(node));
    node=stream?.resolve(node)??node;
    revealWordOutline(node, documentRoot);
    node.scrollIntoView({ block: 'nearest' });
    paperSelection.selectWord(node);
  };
  if (wordEditable()) markWordEditableRanges(word, bodyParagraphs, signal);
  layout.comments.mount(list(word.comments), bodyParagraphs, (node, range) => {
    const start = range && { node: range.startContainer, offset: range.startOffset };
    const end = range && { node: range.endContainer, offset: range.endOffset };
    jumpToParagraph(node);
    if (start && end) {
      range.setStart(start.node, start.offset);
      range.setEnd(end.node, end.offset);
    }
    const firstLine = range?.getClientRects()[0];
    const viewport = documentRoot.getBoundingClientRect();
    if (firstLine && (firstLine.top < viewport.top + 12 || firstLine.bottom > viewport.bottom - 12)) {
      documentRoot.scrollTop += firstLine.top - viewport.top - 16;
    }
  }, signal);
  const originalAnchors = new Map<string, HTMLElement>();
  if (context.review.mode === 'original-markup') {
    const byId = new Map(list(word.revisions).map(item => [text(item.id), item]));
    for (const anchor of list(word.reviewAnchors)) {
      const key = text(anchor.id);
      const mark = byId.get(key);
      const paragraph = fragmentAt(text(anchor.paragraphId));
      if (!paragraph || !mark) continue;
      originalAnchors.set(key, paragraph);
      const keys = paragraph.dataset.wordOriginalChanges;
      paragraph.dataset.wordOriginalChanges = keys ? keys + ' ' + key : key;
    }
  }
  const locate = (ids: string[]) => {
    const members = new Set(ids);
    const previous = documentRoot.querySelector('[data-word-revision-located]');
    previous?.removeAttribute('data-word-revision-located');
    if (context.review.mode === 'original-markup') {
      const paragraph = ids.map(key => originalAnchors.get(key)).find(Boolean);
      if (!paragraph) return undefined;
      jumpToParagraph(paragraph);
      paragraph.dataset.wordRevisionLocated = '';
      return paragraph;
    }
    const roots = stream?.roots() ?? [documentRoot];
    const marks = roots.flatMap(root => [...root.querySelectorAll<HTMLElement>('[data-word-revision]')])
      .filter(node => node.dataset.wordRevisionVisible === 'true' && members.has(node.dataset.wordRevision ?? ''));
    const mark = marks.find(node => node.dataset.wordRevisionBadge === undefined) ?? marks[0];
    const paragraph = mark?.closest<HTMLElement>('[data-paragraph]');
    if (!mark || !paragraph) return undefined;
    jumpToParagraph(paragraph);
    mark.dataset.wordRevisionLocated = '';
    const selection = window.getSelection();
    selection?.removeAllRanges();
    if (selection && !mark.hasAttribute('data-word-revision-badge') && mark.textContent) {
      const range = window.document.createRange();
      range.selectNodeContents(mark);
      selection.addRange(range);
    }
    return mark;
  };
  const navigationRevision = context.document?.revision;
  layout.nav.mount({
    word, wordPage: context.pagination.page, ...optionalField('wordSection', layout.section), signal, editing: editable,
    current: () => context.document?.revision === navigationRevision,
    bodyParagraphs, pages, pictureUrl, pageOf, fragmentAt, jumpToParagraph, noteTarget,
    roots: () => stream?.roots(true) ?? pages, ...optionalField('jump', pagesView?.jump),
    holdRange: (first, last) => stream?.holdRange(first, last),
  });

  function restore({ prior, grouping, groupedObjects, groupedMembers, wordViewport, restoreWordSelection }: RestoreTarget) {
    const paragraphId = text(prior.paragraph?.id);
    const pictureId = text(prior.picture?.drawingId);
    const graphicId = text(prior.attachment?.drawingId ?? prior.chart?.drawingId ?? prior.diagram?.drawingId ?? prior.shape?.drawingId ?? prior.textBox?.drawingId);
    const previousText = text(prior.paragraph?.text);
    const previousRange = { start: prior.start ?? 0, end: prior.end ?? previousText.length };
    const previousCells = prior.cellRange;
    const previousTableId = text(prior.table?.id);
    if (wordViewport) {
      const anchored = fragmentAt(wordViewport.id, wordViewport.offset);
      if (anchored) {
        pagesView?.jump(pageOf(anchored));
        revealWordOutline(anchored, documentRoot);
        documentRoot.scrollTop += anchored.getBoundingClientRect().top - documentRoot.getBoundingClientRect().top - wordViewport.top;
      }
    }
    if (wordEditable()) {
      const selected = bodyParagraphs.get(paragraphId)?.find(node => pageOf(node) === context.pagination.page)
        ?? fragmentAt(paragraphId, wordTarget.start) ?? pages[context.pagination.page - 1]?.querySelector('[data-paragraph]');
      const nextId = selected?.getAttribute('data-paragraph');
      const retained = nextId === paragraphId && text(wordNodes.get(paragraphId)?.text) === previousText ? previousRange : undefined;
      const picture = pictureId && documentRoot.querySelector<HTMLElement>('[data-word-picture="' + CSS.escape(pictureId) + '"]');
      const graphic = graphicId && documentRoot.querySelector<HTMLElement>('[data-word-graphic="' + CSS.escape(graphicId) + '"]');
      const tableId = previousCells && nextId === paragraphId && !picture && !graphic
        ? selected?.closest<HTMLElement>('[data-word-table]')?.dataset.wordTable : undefined;
      const cells = previousCells && tableId
        ? retainedWordCells(previousCells, wordNodes.get(tableId), previousTableId) : undefined;
      paperSelection.selectWord(picture || graphic || selected || undefined, undefined, retained ?? (cells && { start: 0, end: 0 }), cells);
      const objectFrame = picture || graphic;
      if (objectFrame && !groupedObjects.length && !wordEditing.edits.selection && window.document.activeElement === window.document.body
        && host.isConnected && !host.closest('[hidden]')) objectFrame.focus({preventScroll:true});
      grouping.restore(groupedObjects,groupedMembers);
      if (restoreWordSelection && retained && !picture && !graphic && selected) {
        const start = fragmentAt(paragraphId, retained.start);
        const end = fragmentAt(paragraphId, retained.end, true);
        if (start && end) {
          const first = wordTextPoint(start, retained.start);
          const last = wordTextPoint(end, retained.end);
          pagesView?.jump(pageOf(start));
          start.scrollIntoView({ block: 'nearest' });
          window.getSelection()?.setBaseAndExtent(first.node, first.offset, last.node, last.offset);
        }
      }
    }
    if ((wordEditable() || context.formsProtected()) && wordEditing.edits.selection) {
      place(wordEditing.edits.selection, true);
    }
    wordEditing.edits.selection = undefined;
  }
  return { stream, place, locate, restore, fragments: editable && !flow ? bodyParagraphs : undefined };
}
