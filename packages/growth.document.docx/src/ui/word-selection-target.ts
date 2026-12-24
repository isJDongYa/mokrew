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
import { records as list, numeric as number, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import type { WordRevisionRange } from '@mokrew/docx-shared/revision-selection';
import { clearDiagramNode } from './word-diagram.js';
import type { WordEquationAddress } from './word-equation-mode.js';
import { selectedWordListRange } from './word-list-marker.js';
import type { WordParagraphIndex } from './word-paragraphs.js';
import { wordSourceOffset } from './word/render/word-paragraph-flow.js';
import { plainWordSelection } from './word-reading-tools.js';
import type { WordReview } from './word-review.js';
import type { createWordSelectionSurface } from './word-selection-surface.js';
import { paintWordCellRange, wordCell, wordCellParagraph, wordCellRange, wordTableCells, wordTableMetrics } from './word-table-selection.js';
import type { WordSelection } from './word-workbench.js';

export type WordPaperFocus = {
  control?: HTMLElement;
  group?: HTMLElement;
  field?: HTMLElement;
  page?: { index: number; scrollTop: number };
  section?: string;
  equation?: WordEquationAddress;
  term?: Element;
};

export type TargetHost = {
  documentRoot: HTMLElement;
  paragraphs: WordParagraphIndex;
  wordPictures: Map<string, Fields>;
  wordGraphics: Map<string, Fields>;
  originalPictures: Map<string, { width: number; height: number; rotation: number }>;
  wordTarget: WordSelection;
  focus: WordPaperFocus;
  surface: ReturnType<typeof createWordSelectionSurface>;
  readonly pages: readonly HTMLElement[];
  readonly review: Pick<WordReview, 'activeId' | 'orientation' | 'select'>;
  readonly model: Fields;
  readonly file: { format: string; mode: string; revision: number } | undefined;
  readonly signal: AbortSignal;
  wordEditable(): boolean;
  equationAt(node: Element): WordEquationAddress | undefined;
  schedulePaperPositions(): void;
  paintWordPageStatus(): void;
  updateCount(selection: string, whole?: boolean): void;
  placePictureTools(element: HTMLElement): void;
  syncWordLanguage(): void;
  refreshRulers(): void;
  refreshSelection(): void;
  scheduleRibbon(): void;
};

// Resolve the active caret in the frame's own CSS coordinates, including at page zoom.
function revealBoxSelection(frame: HTMLElement, selection?: Selection | null) {
  const node = selection?.focusNode;
  const story = frame.querySelector<HTMLElement>('[data-word-box-layout]');
  if (!node || !story || !story.contains(node)) return;
  const range = story.ownerDocument.createRange();
  range.setStart(node, selection.focusOffset);
  range.collapse(true);
  const line = range.getClientRects()[0];
  const rect = story.getBoundingClientRect();
  if (!line || !rect.height || !rect.width) return;
  const shift = (from: number, to: number) => Math.min(0, from) + Math.max(0, to);
  story.scrollBy({
    top: shift(line.top - rect.top, line.bottom - rect.bottom) * story.offsetHeight / rect.height,
    left: shift(line.left - rect.left, line.right - rect.right) * story.offsetWidth / rect.width,
  });
}

// Keep the range in document offsets, even when the browser selection spans
// multiple page fragments, or the active paragraph survives a projection.
export function wordSelectionTarget(host: TargetHost) {
  const { documentRoot, wordTarget, wordPictures, wordGraphics, originalPictures,
    wordEditable, schedulePaperPositions, paintWordPageStatus, scheduleRibbon, placePictureTools, syncWordLanguage } = host;
  const { wordNodes, wordControlParagraphs, wordTextBoxParagraphs } = host.paragraphs;
  const paper = documentRoot.ownerDocument;

  function selectWord(node?: Element, selection?: Selection | null, retained?: { start: number; end: number },
    cellRange?: WordSelection['cellRange']): void {
    if (host.file?.format !== 'docx' || !wordEditable() || !node) return;
    schedulePaperPositions();
    const focus = selection?.focusNode;
    const position = focus instanceof Element ? focus : focus?.parentElement;
    if (host.pages.length && position && documentRoot.contains(position)) {
      const page = position.closest<HTMLElement>('.office-page[data-document-page]');
      const index = Number(page?.dataset.documentPage);
      if (page && host.pages[index - 1] === page) {
        host.focus.page = { index, scrollTop: documentRoot.scrollTop };
        paintWordPageStatus();
      }
    }
    // Keep the paper control while its date picker or the ribbon has focus.
    if (node !== documentRoot && documentRoot.contains(node)) {
      const control = node.closest<HTMLElement>('[data-word-control-id]')
        ?? (position && node.contains(position) ? position.closest<HTMLElement>('[data-word-control-id]') : null);
      const previous=host.focus.control, previousGroup=host.focus.group;
      const group=node.closest<HTMLElement>('[data-word-group-id]');
      if(group)host.focus.group=group;
      else delete host.focus.group;
      if (control && (!selection || selection.isCollapsed ||
        control.contains(selection.anchorNode) && control.contains(selection.focusNode))) host.focus.control = control;
      else delete host.focus.control;
      if(previous!==host.focus.control||previousGroup!==host.focus.group) scheduleRibbon();
    }
    const field = node.closest<HTMLElement>('[data-word-field-id]:not([hidden])')
      ?? (position && node.contains(position) ? position.closest<HTMLElement>('[data-word-field-id]:not([hidden])') : null) ?? undefined;
    if (field !== host.focus.field) {
      host.focus.field?.removeAttribute('data-word-field-focused');
      if (field) host.focus.field = field;
      else delete host.focus.field;
      host.focus.field?.setAttribute('data-word-field-focused', '');
    }
    const visibleChange = node.closest<HTMLElement>('[data-word-revision-visible="true"]');
    const revision = visibleChange?.dataset.wordRevision;
    if (visibleChange && revision && revision !== host.review.activeId) {
      // Selecting another change on the paper must move the pane's location
      // outline, but must not replace a caret or selection made by the user.
      const located = documentRoot.querySelector('[data-word-revision-located]');
      if (located && located !== visibleChange) {
        located.removeAttribute('data-word-revision-located');
        visibleChange.dataset.wordRevisionLocated = '';
      }
      host.review.select(revision);
      scheduleRibbon();
    }
    const pictureElement = node.closest<HTMLElement>('[data-word-picture]');
    const graphicElement = node.closest<HTMLElement>('[data-word-graphic]');
    const anchor = (pictureElement ?? graphicElement)?.dataset.wordFloatingAnchor ?? graphicElement?.dataset.wordEmbeddedAnchor;
    const owner = node.closest<HTMLElement>('[data-paragraph]');
    const selected = anchor && !wordTextBoxParagraphs.has(owner?.dataset.paragraph ?? '')
      ? documentRoot.querySelector<HTMLElement>('[data-paragraph="' + CSS.escape(anchor) + '"]') : owner;
    const paragraph = selected?.dataset.paragraph ?? '';
    const block = wordNodes.get(paragraph || anchor || '');
    const find = (key: string) => wordNodes.get(node.closest<HTMLElement>('[data-word-' + key + ']')?.getAttribute('data-word-' + key) ?? '');
    const table = find('table'); const row = find('row'); const cell = find('cell');
    const picture = wordPictures.get(pictureElement?.dataset.wordPicture ?? '');
    const graphic = wordGraphics.get(graphicElement?.dataset.wordGraphic ?? '');
    const chart = graphic?.drawingKind === 'chart' ? graphic : undefined;
    const attachment = graphic?.drawingKind === 'embedded-object' ? graphic : undefined;
    const selectedNodeId = graphicElement?.dataset.wordDiagramNode;
    // Selecting a SmartArt node fires both the drawing click and a later
    // selectionchange. Reuse the target for that second notification so it
    // cannot replace the ribbon anchor of the form the user just opened.
    const priorDiagram = wordTarget.diagram;
    const diagram = graphic?.drawingKind !== 'diagram' ? undefined : !selectedNodeId ? graphic
      : priorDiagram && priorDiagram.selectedNodeId === selectedNodeId &&
        priorDiagram.drawingId === graphic.drawingId && priorDiagram.diagram === graphic.diagram &&
        wordTarget.paragraph === block ? priorDiagram : { ...graphic, selectedNodeId };
    const diagramNodeChanged = priorDiagram?.selectedNodeId !== diagram?.selectedNodeId;
    const shape = graphic?.drawingKind === 'shape' ? graphic : undefined;
    const textBox = graphic?.drawingKind === 'text-box' ? graphic : undefined;
    const floatPlane = pictureElement?.closest('[data-word-float-plane]');
    const floatingPeers = floatPlane
      ? [...floatPlane.querySelectorAll<HTMLElement>('[data-word-picture]')].map(frame => frame.dataset.wordPicture)
      : undefined;
    if (!block && !table && !attachment) return;
    const equation = host.equationAt(node);
    const equationElement = equation && node.closest<HTMLElement>('[data-word-equation-ordinal]');
    const equationChanged = equation?.paragraphId !== host.focus.equation?.paragraphId || equation?.ordinal !== host.focus.equation?.ordinal;
    if (equationChanged) {
      if (!equation) delete host.focus.term;
      if (equation) host.focus.equation = equation;
      else delete host.focus.equation;
      scheduleRibbon();
    }
    let start = retained?.start ?? 0;
    let end = retained?.end ?? text(block?.text).length;
    let listRange: WordSelection['listRange'];
    let revisionRange: WordRevisionRange | undefined;
    let backward: boolean | undefined;
    if (selected && selection?.rangeCount) {
      const range = selection.getRangeAt(0);
      const containingParagraph = (node: Node) => (node instanceof Element ? node : node.parentElement)?.closest<HTMLElement>('[data-paragraph]');
      const first = containingParagraph(range.startContainer);
      const last = containingParagraph(range.endContainer);
      if (!range.collapsed && first?.dataset.paragraph && last?.dataset.paragraph
        && documentRoot.contains(first) && documentRoot.contains(last)
        && !first.closest('.word-page-story, .word-page-notes') && !last.closest('.word-page-story, .word-page-notes')) {
        backward = selection.anchorNode !== range.startContainer || selection.anchorOffset !== range.startOffset;
        revisionRange = {
          start: { paragraphId: first.dataset.paragraph, offset: wordSourceOffset(first, { node: range.startContainer, offset: range.startOffset }) },
          end: { paragraphId: last.dataset.paragraph, offset: wordSourceOffset(last, { node: range.endContainer, offset: range.endOffset }) },
        };
      }
      if (first?.dataset.paragraph === paragraph && last?.dataset.paragraph === paragraph) {
        start = Math.min(end, wordSourceOffset(first, { node: range.startContainer, offset: range.startOffset }));
        end = range.collapsed ? start : Math.min(end, wordSourceOffset(last, { node: range.endContainer, offset: range.endOffset }));
      } else if (!range.collapsed && first && last && first !== last && documentRoot.contains(first) && documentRoot.contains(last)) {
        cellRange ??= wordCellRange(wordCell(first), wordCell(last));
        if (!cellRange) listRange = selectedWordListRange(documentRoot, range, first, last);
        start = end = 0;
      }
    }
    if (cellRange) start = end = 0;
    const section = host.surface.sectionAt(node) || host.focus.section;
    const editingBoxText = wordTextBoxParagraphs.has(paragraph);
    const activeObject = pictureElement ?? (editingBoxText ? undefined : graphicElement) ?? equationElement;
    if (!equationChanged && wordTarget.paragraph === block && wordTarget.picture === picture && wordTarget.chart === chart && wordTarget.attachment === attachment && wordTarget.diagram === diagram
      && wordTarget.shape === shape && wordTarget.textBox === textBox
      && wordTarget.table === table && wordTarget.cell === cell && wordTarget.start === start && wordTarget.end === end
      && wordTarget.backward === backward
      && wordTarget.revisionRange?.start.paragraphId === revisionRange?.start.paragraphId
      && wordTarget.revisionRange?.start.offset === revisionRange?.start.offset
      && wordTarget.revisionRange?.end.paragraphId === revisionRange?.end.paragraphId
      && wordTarget.revisionRange?.end.offset === revisionRange?.end.offset
      && wordTarget.listRange?.startParagraphId === listRange?.startParagraphId && wordTarget.listRange?.endParagraphId === listRange?.endParagraphId
      && wordTarget.cellRange?.startCellId === cellRange?.startCellId && wordTarget.cellRange?.endCellId === cellRange?.endCellId
      && wordTarget.cellRange?.gridRowId === cellRange?.gridRowId && wordTarget.cellRange?.gridColumn === cellRange?.gridColumn
      && host.focus.section === section && (!activeObject || activeObject.hasAttribute('data-selected'))
      && (!selected || selected.classList.contains('office-active-object'))) return;
    if (section!==undefined) host.focus.section = section;
    else delete host.focus.section;
    // A keyboard selection can be followed by a toolbar click in the same
    // frame. Replace the old typing command before that click is dispatched.
    const textSelectionChanged = (start !== end || wordTarget.start !== wordTarget.end || listRange || wordTarget.listRange) &&
      (wordTarget.paragraph !== block || wordTarget.start !== start || wordTarget.end !== end ||
       wordTarget.backward !== backward || wordTarget.listRange !== listRange);
    const rangeChanged = textSelectionChanged || wordTarget.cellRange?.startCellId !== cellRange?.startCellId ||
      wordTarget.cellRange?.endCellId !== cellRange?.endCellId || wordTarget.cellRange?.gridRowId !== cellRange?.gridRowId ||
      wordTarget.cellRange?.gridColumn !== cellRange?.gridColumn;
    const selectionText = selection && !selection.isCollapsed ? plainWordSelection(documentRoot, selection, 'count') : '';
    // Selecting the entire manuscript includes referenced notes and text
    // frames, which need not be descendants of the on-screen DOM range.
    const bodyBlocks=revisionRange && !cellRange ? list(host.model.blocks) : undefined;
    const whole=!!(revisionRange && bodyBlocks && revisionRange.start.offset===0
      && revisionRange.start.paragraphId===bodyBlocks[0]?.id && revisionRange.end.paragraphId===bodyBlocks.at(-1)?.id
      && revisionRange.end.offset===text(bodyBlocks.at(-1)?.text).length);
    host.updateCount(selectionText, whole);
    // A caret moving inside the active body paragraph has no object or
    // cell highlights to remove. Keep the new AST target and offsets even
    // when the active DOM node survives an incremental text projection.
    const sameBodyCaret = selection?.isCollapsed && !equationChanged && !activeObject && !graphicElement
      && !cellRange && !table && !wordTarget.cellRange && !wordTarget.table && !wordTarget.picture
      && !wordTarget.attachment && !wordTarget.chart && !wordTarget.diagram && !wordTarget.shape && !wordTarget.textBox
      && wordTarget.paragraph?.id === paragraph && selected?.classList.contains('office-active-object')
      && selected.matches('.office-page > p[data-word-paper-text]');
    Object.assign(wordTarget, { paragraph: block, picture, chart, attachment, diagram, shape, textBox,
      textBoxes: textBox ? [...wordGraphics.values()].filter(item => item.drawingKind === 'text-box') : undefined,
      floatingPeers, table, row, cell, start, end, listRange, cellRange, revisionRange, backward,
      nestedTextRange: revisionRange && [revisionRange.start,revisionRange.end].some(({paragraphId}) =>
        wordControlParagraphs.has(paragraphId) || wordTextBoxParagraphs.has(paragraphId)),
      tableMetrics: table ? wordTableMetrics(node.closest<HTMLTableElement>('[data-word-table]'),true) : undefined });
    if (!sameBodyCaret) {
      documentRoot.querySelector('.office-active-object')?.classList.remove('office-active-object');
      selected?.classList.add('office-active-object');
      paintWordCellRange(documentRoot, cellRange);
      if (cellRange && table) host.updateCount(selectedCellText(table));
      const previous = documentRoot.querySelector<HTMLElement>(':is([data-word-picture],[data-word-graphic],[data-word-equation-ordinal])[data-selected]');
      if (previous?.dataset.wordDiagramNode && previous !== graphicElement) clearDiagramNode(previous);
      previous?.removeAttribute('data-selected');
      documentRoot.querySelector('[data-word-text-edit]')?.removeAttribute('data-word-text-edit');
    }
    if (picture && pictureElement) {
      pictureElement.dataset.selected = '';
      const key = text(picture.drawingId);
      if (!originalPictures.has(key)) originalPictures.set(key,{width:number(picture.width),height:number(picture.height),rotation:number(picture.rotation)});
      placePictureTools(pictureElement);
    }
    if (graphic && graphicElement) {
      if (editingBoxText) {
        graphicElement.dataset.wordTextEdit = '';
        revealBoxSelection(graphicElement, selection);
      } else graphicElement.dataset.selected = '';
    }
    if (equationElement) equationElement.dataset.selected = '';
    syncWordLanguage();
    host.refreshRulers();
    // Change the editing target and the corresponding controls together.
    if ((rangeChanged || diagramNodeChanged) && !host.signal.aborted && host.file?.mode === 'edit') {
      host.refreshSelection();
    } else scheduleRibbon();
  }
  function selectedCellText(table:Fields):string {
    const chosen=new Set(wordTableCells(documentRoot,text(table.id))
      .filter(cell=>cell.hasAttribute('data-word-cell-selected')).map(cell=>cell.dataset.wordCell));
    const contents=(block:Fields):string=>block.type==='table'
      ? list(block.rows).flatMap(row=>list(row.cells).flatMap(cell=>list(cell.blocks).map(contents))).join('\n')
      : text(block.text);
    return list(table.rows).flatMap(row=>list(row.cells).filter(cell=>chosen.has(text(cell.id)))
      .flatMap(cell=>list(cell.blocks).map(contents))).join('\n');
  }
  function selectWordCells(cell: HTMLTableCellElement, range: NonNullable<WordSelection['cellRange']>): void {
    documentRoot.focus({ preventScroll: true });
    paper.getSelection()?.removeAllRanges();
    const paragraph = wordCellParagraph(cell);
    if (range.startCellId === range.endCellId && paragraph?.hasAttribute('data-word-paper-text')
      && !cell.closest('[data-word-repeated-header]')) paper.getSelection()?.collapse(paragraph, 0);
    selectWord(paragraph ?? cell, undefined, { start: 0, end: 0 }, range);
  }

  return { selectWord, selectWordCells, selectedCellText };
}
