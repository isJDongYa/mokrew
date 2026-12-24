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
import { stringValue as text } from '@mokrew/contracts/field-values';
import { wordFormatPreview, type FormatPreviewHost } from './word-format-preview.js';
import type { WordQuickSelection } from './word-context-menu.js';
import { wordRangeAllowed, wordRunFormatting } from './word-format-controls.js';
import { wordPaintFormat, type WordFormatSample } from './word-format-painter.js';
import { wordParagraphSelection } from './word-paragraphs.js';
import { wordPaperSelection, type WordHistorySelection } from './word-paper-input.js';
import { wordFragmentEnd, wordFragmentStart, wordSourceOffset } from './word/render/word-paragraph-flow.js';
import { wordSelectionTarget, type TargetHost } from './word-selection-target.js';
import { paintWordCellRange, wordCell, wordCellRange } from './word-table-selection.js';
import { wordTableNavigation, type TableNavigationHost } from './word-table-navigation.js';
import { mountWordTextDrop, type TextDropHost } from './word-text-drop.js';
import type { WordSelection } from './word-workbench.js';
import { bindWordPaperKeys, type WordKeyActions } from './word-paper-keys.js';

export type SelectionHost = TargetHost & FormatPreviewHost & TableNavigationHost & TextDropHost & {
  keys: WordKeyActions;
  extend(event:PointerEvent): ((end:PointerEvent)=>void) | undefined;
  wordCarets: WeakMap<HTMLElement, number>;
  readonly story: boolean;
  readonly composing: boolean;
  readonly restoring: boolean;
  readonly brush: WordFormatSample & { persistent: boolean; marker?: boolean } | undefined;
  beginPointer(story: boolean, element: Element): void;
  rememberMode(revision: number, range: WordHistorySelection): void;
  prepareWordQuickAction(selection: WordQuickSelection): Promise<boolean>;
  stopBrush(): void;
  panel: HTMLElement;
  groupMembers(): readonly string[];
  activate(tab: 'equation' | 'picture' | 'word-shapes'): void;
  syncRibbon(): void;
  showWordFormatBar(event?: MouseEvent): void;
};

export function mountWordPaperSelection(host: SelectionHost) {
  const { documentRoot, signal, app, wordTarget, wordEditable, wordCarets, surface: wordSurface,
    prepareWordQuickAction, syncRibbon, flushWordRibbon, scheduleRibbon, showWordFormatBar } = host;
  const paper = documentRoot.ownerDocument;
  const ownerView = paper.defaultView;
  if (!ownerView) throw new Error('Word selection requires a mounted document');
  const view = ownerView;
  const selection = wordSelectionTarget(host);
  const { selectWord, selectWordCells } = selection;
  const table = wordTableNavigation(host, selection);
  const preview = wordFormatPreview(host);
  bindWordPaperKeys(host, selection, table, wordInputTarget);
  let wordInactiveHighlight: Highlight | undefined;

  host.panel.addEventListener('focusin', event => {
    const target = event.target;
    if (!(target instanceof Element)) return;
    selectWord(target);
    if (!wordEditable() || !target.matches('[data-word-picture][data-selected]')) return;
    const members = host.groupMembers();
    const grouped = members.length > 1 && members.includes(target.getAttribute('data-word-picture') ?? '');
    syncRibbon();
    host.activate(grouped ? 'word-shapes' : 'picture');
  }, { signal });

  function wordInputTarget(target: EventTarget | null): HTMLElement | undefined {
    return target instanceof Element ? target.closest<HTMLElement>('p[data-inline-editable]') ?? undefined : undefined;
  }
  function wordFloatingObjectsAt(x: number, y: number): HTMLElement[] {
    const matched = paper.elementsFromPoint(x, y).flatMap(node => {
      const object = node.closest<HTMLElement>(':is([data-word-picture],[data-word-graphic])[data-word-floating-anchor]');
      return object && documentRoot.contains(object) ? [object] : [];
    });
    return [...new Set(matched)];
  }
  function nextWordFloatingObject(x: number, y: number): HTMLElement | undefined {
    const objects = wordFloatingObjectsAt(x, y);
    if (objects.length < 2) return;
    const active = objects.findIndex(object => object.hasAttribute('data-selected'));
    return objects[active < 0 ? 1 : (active + 1) % objects.length];
  }
  function selectWordFloatingObject(object: HTMLElement): void {
    if (!object.isConnected || !wordEditable()) return;
    paper.getSelection()?.removeAllRanges();
    selectWord(object);
    object.focus({ preventScroll: true });
    syncRibbon();
    if (object.dataset.wordPicture) host.activate('picture');
  }

  let extendWordSelection: ReturnType<SelectionHost["extend"]>;
  let wordPointerCell: HTMLTableCellElement | undefined;
  let lastPaperClick: { id: number; x: number; y: number } | undefined;
  documentRoot.addEventListener('pointerdown', event => {
    if (host.file?.format !== 'docx' || !(event.target instanceof Element)) return;
    const bounds = documentRoot.getBoundingClientRect();
    const scrollbar = event.clientX >= bounds.left + documentRoot.clientWidth
      || event.clientY >= bounds.top + documentRoot.clientHeight;
    if (event.button === 0 && !scrollbar && !event.target.closest('.office-page, button, input, select')) event.preventDefault();
    if (host.file.mode !== 'edit') return;
    if ((event.button === 2 || event.altKey) && wordFloatingObjectsAt(event.clientX, event.clientY)
      .some(object => object.hasAttribute('data-selected'))) event.preventDefault();
    if (event.button !== 0) return;
    extendWordSelection = wordEditable() && !host.story && !host.brush && !host.composing ? host.extend(event) : undefined;
    host.beginPointer(Boolean(event.target.closest('[data-word-story]')), event.target);
    lastPaperClick = { id: event.pointerId, x: event.clientX, y: event.clientY };
    const target = wordCell(event.target);
    const table = target?.closest('[data-word-table]');
    const previous = wordTarget.cell?.id;
    const shiftAnchor = event.shiftKey && previous
      ? [...(table?.querySelectorAll<HTMLTableCellElement>('[data-word-cell]') ?? [])].find(cell => cell.dataset.wordCell === previous)
      : undefined;
    wordPointerCell = shiftAnchor || target;
  }, { signal });
  // Keep the browser's character anchor intact while the drag can return to
  // its source cell. Only the rectangular preview is visible across cells.
  let wordDragEnd: HTMLTableCellElement | undefined;
  const clearTablePreview = () => {
    if (!wordDragEnd) return;
    wordDragEnd = undefined;
    documentRoot.removeAttribute('data-word-cell-drag');
    paintWordCellRange(documentRoot, wordTarget.cellRange);
  };
  documentRoot.addEventListener('pointermove', event => {
    if (!wordPointerCell || !wordEditable() || !(event.buttons & 1) || !(event.target instanceof Element)) return;
    const next = wordCell(event.target);
    const range = wordCellRange(wordPointerCell, next);
    if (!range || !next) { clearTablePreview(); return }
    if (next === wordDragEnd) return;
    wordDragEnd = next;
    documentRoot.setAttribute('data-word-cell-drag','');
    paintWordCellRange(documentRoot,range);
  }, { signal });
  const cancelTablePreview = () => {
    clearTablePreview();
    wordPointerCell = undefined;
    extendWordSelection = undefined;
    lastPaperClick = undefined;
  };
  view.addEventListener('pointerup', event => {
    if (!(event.target instanceof Node) || !documentRoot.contains(event.target)) cancelTablePreview();
    else clearTablePreview();
  }, { capture:true,signal });
  view.addEventListener('pointercancel', cancelTablePreview, { signal });
  view.addEventListener('blur', cancelTablePreview, { signal });

  documentRoot.addEventListener('pointerup', event => {
    if (event.button !== 0) return;
    const start = lastPaperClick;
    lastPaperClick = undefined;
    const extend=extendWordSelection;
    extendWordSelection=undefined;
    if (wordEditable()) extend?.(event);
    const paragraph = wordInputTarget(event.target);
    if (paragraph) {
      const range = paper.caretRangeFromPoint(event.clientX, event.clientY);
      if (range && paragraph.contains(range.startContainer)) wordCarets.set(paragraph,
        wordSourceOffset(paragraph, { node: range.startContainer, offset: range.startOffset }));
    }
    if (event.target instanceof Element) {
      const page = event.target.closest<HTMLElement>('.office-page');
      const simpleClick = start?.id === event.pointerId && Math.hypot(event.clientX - start.x, event.clientY - start.y) <= 4
        && event.button === 0 && !event.shiftKey && wordEditable();
      const marker = simpleClick && event.target.closest('.word-list-marker');
      const item = marker && marker.closest<HTMLElement>('p[data-word-paper-text]')?.dataset.paragraph;
      if (item) {
        event.preventDefault();
        host.place(wordParagraphSelection(item, 0, 0), true);
        syncRibbon();
        return;
      }
      const nextDrawing = simpleClick && event.altKey && nextWordFloatingObject(event.clientX, event.clientY);
      if (nextDrawing) {
        event.preventDefault();
        selectWordFloatingObject(nextDrawing);
        return;
      }
      const blank = simpleClick
        && !event.target.closest('[data-paragraph], [data-word-story], [data-word-picture], [data-word-graphic], button, input, select, a');
      const paperBlank = blank && page && !host.story;
      if (paperBlank && !wordPaperSelection(documentRoot)) {
        const area = event.target.closest('[data-word-cell], .word-column') ?? page;
        const candidates = [...area.querySelectorAll<HTMLElement>('p[data-word-paper-text]')].filter(node => node.getClientRects().length);
        const nearest = candidates.reduce<HTMLElement | undefined>((prior, node) => {
          const distance = (item: HTMLElement) => {
            const rect = item.getBoundingClientRect();
            return Math.hypot(Math.max(0, rect.left - event.clientX, event.clientX - rect.right),
              Math.max(0, rect.top - event.clientY, event.clientY - rect.bottom));
          };
          return !prior || distance(node) < distance(prior) ? node : prior;
        }, undefined);
        if (nearest?.dataset.paragraph) {
          const id = nearest.dataset.paragraph;
          const after = event.clientY >= nearest.getBoundingClientRect().top;
          const offset = after ? wordFragmentEnd(nearest) : wordFragmentStart(nearest);
          host.place(wordParagraphSelection(id, offset, offset), true);
        }
      }
      const pointedChange = host.review.orientation && simpleClick
        ? event.target.closest<HTMLElement>('[data-word-revision-visible="true"]') : null;
      documentRoot.querySelector('[data-word-revision-located]')?.removeAttribute('data-word-revision-located');
      if (pointedChange) pointedChange.dataset.wordRevisionLocated = '';
      const cells = wordCellRange(wordPointerCell, wordCell(event.target));
      wordPointerCell = undefined;
      const selection = paper.getSelection();
      if (blank && !page) {
        host.formatBar?.();
        clearWordInactiveSelection();
        if (host.focus.equation || wordTarget.picture || wordTarget.attachment || wordTarget.chart || wordTarget.diagram || wordTarget.shape || wordTarget.textBox || wordTarget.cellRange) {
          delete host.focus.equation;
          const keys:(keyof WordSelection)[]=[
            'attachment','webLayout','paragraph','picture','chart','diagram',
            'shape','textBox','textBoxes','floatingPeers','start','end',
            'typingFormat','listRange','revisionRange','nestedTextRange','backward','cellRange',
            'tableMetrics','table','row','cell',
          ];
          for (const key of keys) delete wordTarget[key];
          documentRoot.querySelectorAll(':is([data-word-picture],[data-word-graphic],[data-word-equation-ordinal])[data-selected]')
            .forEach(node => node.removeAttribute('data-selected'));
          documentRoot.querySelector('[data-word-text-edit]')?.removeAttribute('data-word-text-edit');
          documentRoot.querySelector('.office-active-object')?.classList.remove('office-active-object');
          paintWordCellRange(documentRoot);
          host.refreshRulers();
          scheduleRibbon();
        }
        return;
      }
      const caret = paperBlank && wordSurface.bodyParagraph(selection?.focusNode ?? null);
      // A text box needs its own tab stop for selecting and moving the object.
      // Once the user places a text range inside it, focus the editing host
      // before the first IME input and keep both endpoints in their original order.
      const active = paper.activeElement;
      const textTarget = event.target.closest<HTMLElement>('[data-word-paper-text]');
      if (!cells && !host.composing && documentRoot.hasAttribute('data-word-paper-editor') &&
        active && active !== documentRoot && documentRoot.contains(active) && textTarget && active.contains(textTarget) &&
        selection?.anchorNode && selection.focusNode && textTarget.contains(selection.focusNode) && wordPaperSelection(documentRoot)) {
        const { anchorNode, anchorOffset, focusNode, focusOffset } = selection;
        documentRoot.focus({ preventScroll:true });
        selection.setBaseAndExtent(anchorNode,anchorOffset,focusNode,focusOffset);
      }
      if (cells && event.button === 0) {
        const last = wordCell(event.target);
        if (last) {
          selectWordCells(last, cells);
          flushWordRibbon();
          table.showWordTableSelectionTools();
          return;
        }
      }
      // A new paper selection may arrive after edit permission but before
      // the edit projection is mounted. Prefer it to the saved reading range.
      if (host.restoring && host.file?.format === 'docx' && !cells && event.target.closest('[data-paragraph]')) {
        const range = wordPaperSelection(documentRoot) ?? wordSurface.visibleTextRange();
        if (range) {
          host.rememberMode(host.file.revision, range);
        }
      }
      selectWord(caret || event.target, selection, undefined, cells);
      flushWordRibbon();
      const brush = host.brush;
      if (brush && paragraph && wordEditable()) {
        const selected = wordSurface.read('caret');
        if(brush.marker && !selected?.plain)return;
        const ranges = selected?.parts.map(part => part.start === part.end
          ? { ...part, start: 0, end: text(part.paragraph?.text).length } : part);
        if (!ranges || !wordRangeAllowed(host.model,ranges)) return;
        const native = brush.marker ? wordRunFormatting(ranges).patch(brush.format)
          : wordPaintFormat(brush,ranges);
        if (native && selected) {
          const first=ranges[0];
          const after=first?.paragraph && ranges.length===1 && !selected.plain
            ? wordParagraphSelection(text(first.paragraph.id),first.start,first.end) : selected.range;
          if (!brush.persistent) host.stopBrush();
          app.act(async () => {
            if (await prepareWordQuickAction(selected)) {
              await host.applySelection(native, selected.range, after);
            }
          });
          return;
        }
      }
      if (host.equationAt(event.target)) {
        const equation = event.target.closest<HTMLElement>('[data-word-equation-ordinal]');
        if (simpleClick && equation && !event.target.closest('input')) {
          paper.getSelection()?.removeAllRanges();
          // A click inside a term addresses that term. Focusing the frame
          // here instead loses it before the symbol gallery can read it.
          const term = event.target.closest<MathMLElement>('[data-word-math-slot][tabindex]');
          (term ?? equation).focus({ preventScroll: true });
        }
        syncRibbon();
        host.activate('equation');
      }
      const target = event.target.closest<HTMLElement>('[data-word-picture]');
      if (target?.dataset.selected !== undefined && wordTarget.picture) {
        if (simpleClick) {
          paper.getSelection()?.removeAllRanges();
          target.focus({ preventScroll: true });
        }
        syncRibbon();
        host.activate('picture');
      }
      if (simpleClick && (wordTarget.shape || wordTarget.textBox)) {
        const frame = event.target.closest<HTMLElement>(':is([data-word-native-shape],[data-word-text-box])[data-selected]');
        if (frame) {
          paper.getSelection()?.removeAllRanges();
          frame.focus({ preventScroll: true });
        }
      }
      if (event.button === 0) showWordFormatBar(event);
    }
  }, { signal });
  documentRoot.addEventListener('keyup', event => {
    if ((['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight', 'Home', 'End', 'PageUp', 'PageDown'].includes(event.key)
        || (event.metaKey || event.ctrlKey) && event.key.toLowerCase() === 'a') && event.target instanceof Element) {
      if (host.composing || event.isComposing) return;
      if (wordTarget.cellRange && (event.shiftKey && event.key.startsWith('Arrow') || event.key.toLowerCase()==='a')) return;
      const selection = paper.getSelection();
      selectWord(event.target === documentRoot ? wordSurface.bodyParagraph(selection?.focusNode ?? null) : event.target, selection);
      if (event.shiftKey || (event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'a') showWordFormatBar();
      else host.formatBar?.();
    }
  }, { signal });
  // On mouseup inside a backward multi-paragraph selection Chromium may still
  // report the old range. Reconcile the collapse once the native caret settles.
  paper.addEventListener('selectionchange', () => {
    const prior = wordTarget.revisionRange;
    if (!prior || prior.start.paragraphId === prior.end.paragraphId || wordTarget.cellRange ||
        !wordEditable() || host.composing || host.story) return;
    const active = paper.activeElement;
    if (active !== documentRoot && !(active instanceof HTMLElement && active.isContentEditable && documentRoot.contains(active))) return;
    const selection = paper.getSelection();
    if (!selection?.isCollapsed || !selection.rangeCount) return;
    const owner = wordSurface.bodyParagraph(selection.focusNode);
    if (owner && documentRoot.contains(owner)) selectWord(owner, selection);
  }, { signal });
  function clearWordInactiveSelection(): void {
    if (wordInactiveHighlight && CSS.highlights?.get('word-paper-inactive') === wordInactiveHighlight) {
      CSS.highlights.delete('word-paper-inactive');
    }
    wordInactiveHighlight = undefined;
  }
  documentRoot.addEventListener('focusout', () => {
    if (host.file?.format !== 'docx' || !CSS.highlights) return;
    const selection = paper.getSelection();
    if (!selection?.rangeCount || selection.isCollapsed || !wordPaperSelection(documentRoot)) return;
    const range = selection.getRangeAt(0).cloneRange();
    queueMicrotask(() => {
      if (signal.aborted || documentRoot.contains(paper.activeElement) || !documentRoot.contains(range.startContainer)) return;
      CSS.highlights.set('word-paper-inactive', wordInactiveHighlight = new Highlight(range));
    });
  }, { signal });
  documentRoot.addEventListener('focusin', clearWordInactiveSelection, { signal });
  signal.addEventListener('abort', clearWordInactiveSelection, { once: true });

  return {
    ...selection, table, preview,
    mountTextDrag: (signal: AbortSignal) => mountWordTextDrop(host, signal),
    wordInputTarget, wordFloatingObjectsAt,
    nextWordFloatingObject, selectWordFloatingObject, clearWordInactiveSelection,
  };
}
