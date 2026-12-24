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
import type { WordDocumentEditCommand } from '../engine/docxRuntime/wordTypes.js';
import { newWordParagraphId, wordParagraphSelection } from './word-paragraphs.js';
import { wordShapePreview } from './word-shape-geometry.js';
import { wordGroupSelection } from './word-grouping.js';
import { wordPictureCrop } from './word-picture.js';
import { wordTableBorderPreview } from './word-table-border-panel.js';
import { wordCellRange } from './word-table-selection.js';
import { type WordPlacementDrawing, beginWordPlacement, wordAnchorParagraphAt } from './word-placement.js';
import type { WordEditingContext, createWordEditing } from './word-editing.js';
import { optionalField, itemAt, stringValue as text } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { createOfficeRibbon } from '@mokrew/document/ui/office-ribbon';
import type { WordTablePen } from './word-table-border-panel.js';
import type { WordTableBorderMode } from './word-table-border-tool.js';

export function createWordDrawingTools(context: WordEditingContext, wordEditing: ReturnType<typeof createWordEditing>, ops: {
  officeRibbon: ReturnType<typeof createOfficeRibbon>;
  syncRibbon(): void;
  updateObjects(): void;
  leaveParagraph(): void;
  clearBorder(): void;
}) {
  const { app, ribbon, documentRoot, wordTarget, wordEditable, pictures: wordPictures, scheduleRibbon } = context;
  const { wordNodes } = context.paragraphs;
  const { officeRibbon, syncRibbon } = ops;
  const command = (command: WordDocumentEditCommand) => app.act(() => context.write({ command }));
  const local = (caption: Caption) => officeLabel(app, caption);
  const grouping = wordGroupSelection(documentRoot, active => {
    syncRibbon();
    if (active) {
      const ids=grouping.ids();
      officeRibbon.activate(ids.length===1 && wordPictures.has(itemAt(ids, 0))?'picture':'word-shapes');
    }
    ops.updateObjects();
  }, wordEditing.structural, local, command, {
    picture: node => {
      window.getSelection()?.removeAllRanges();
      context.selection.selectWord(node);
      officeRibbon.activate('picture');
    },
    cells: (first,last) => {
      const range=wordCellRange(first,last,true);
      if (range) context.selection.selectWordCells(last,range);
    },
  });
  const previewTableBorder = wordTableBorderPreview(documentRoot);
  let wordTableBorderMode: WordTableBorderMode | undefined;
  const wordTablePen:WordTablePen = {start:()=>setWordTableBorderMode('draw')};
  let pictureCrop: { drawingId: string; frame: HTMLElement; editor: NonNullable<ReturnType<typeof wordPictureCrop>> } | undefined;
  // Position in viewport pixels so zoom and horizontal scrolling do not hide the picture actions.
  function placePictureTools(frame: HTMLElement) {
    const box = frame.getBoundingClientRect(), viewport = documentRoot.getBoundingClientRect();
    const left = viewport.left + 5, right = viewport.left + documentRoot.clientWidth - 5;
    const top = viewport.top + 5, bottom = viewport.top + documentRoot.clientHeight - 5;
    const onLeft = box.right + 31 > right && box.left - 31 >= left;
    const x = onLeft ? box.left - 31 : Math.max(left, Math.min(box.right + 9, right - 22));
    const extra=frame.querySelector('.word-picture-fold')?26:0;
    const buttons=frame.querySelectorAll(':scope > .word-picture-layout-handle, :scope > .word-picture-more').length;
    const y = Math.min(bottom - (26*buttons-4), Math.max(top+extra,box.top - 14));
    frame.toggleAttribute('data-tools-left', onLeft);
    frame.toggleAttribute('data-tools-outside', box.bottom < top || box.top > bottom || box.right < left || box.left > right);
    frame.style.setProperty('--word-tool-x', (x - box.left) + 'px');
    frame.style.setProperty('--word-tool-y', (y - box.top + 14) + 'px');
  }
  function refreshPictureTools() {
    if (!wordTarget.picture) return;
    const frame = documentRoot.querySelector<HTMLElement>('[data-word-picture][data-selected]');
    if (frame) placePictureTools(frame);
  }
  documentRoot.addEventListener('scroll',refreshPictureTools,{signal:context.lifetime,passive:true});
  const pictureViewport = new ResizeObserver(() => {
    refreshPictureTools();
    grouping.showOutline();
  });
  pictureViewport.observe(documentRoot);
  context.lifetime.addEventListener('abort',()=>pictureViewport.disconnect(),{once:true});
  function anchorAt(x: number, y: number): HTMLElement | undefined {
    return wordAnchorParagraphAt(documentRoot, wordNodes, x, y);
  }

  function closeWordPictureCrop(refresh = true): void {
    if (!pictureCrop) return;
    pictureCrop.editor.close();
    pictureCrop = undefined;
    if (refresh) scheduleRibbon();
  }

  function startWordPictureCrop(drawingId: string, ratio?:number): void {
    if (!wordEditing.structural()) return;
    const picture = wordPictures.get(drawingId);
    const selector = '[data-word-picture="' + CSS.escape(drawingId) + '"]';
    const frame = documentRoot.querySelector<HTMLElement>(selector + '[data-selected]') ?? documentRoot.querySelector<HTMLElement>(selector);
    if (!picture || !frame) return;
    closeWordPictureCrop(false);
    cancelWordObjectBox();
    const editor = wordPictureCrop(frame, picture, local, ratio);
    if (!editor) return;
    pictureCrop = { drawingId, frame, editor };
    frame.focus({ preventScroll: true });
    syncRibbon();
    officeRibbon.activate('picture');
  }

  function applyWordPictureCrop(): void {
    if (!pictureCrop) return;
    const { drawingId, editor } = pictureCrop;
    const change = editor.change();
    closeWordPictureCrop();
    if (change) command({ kind: 'word.setImageProperties', drawingId, ...change });
  }

  let wordBoxTool: AbortController | undefined;
  function toggleWordRectangle(mode:'objects'|'cells') {
    context.formatBar?.();
    wordBoxTool?.abort();
    closeWordPictureCrop(false);
    wordEditing.painter.set();
    if (wordTableBorderMode) setWordTableBorderMode();
    grouping.toggleBox(mode);
    documentRoot.focus({preventScroll:true});
  }
  function cancelWordObjectBox(): void {
    if (!grouping.boxActive()) return;
    grouping.cancelBox();
    scheduleRibbon();
  }
  function leaveWordTool(event: Event): void {
    if (!(event instanceof CustomEvent)) return;
    const change: CustomEvent<unknown> = event;
    const active = change.detail;
    if (active !== ribbon.querySelector<HTMLElement>('[role=tab][aria-selected=true]')?.dataset.officeTab)
      cancelWordObjectBox();
    context.formatBar?.();
    if (active !== 'paragraph-layout') ops.leaveParagraph();
    if (active !== 'insert') wordBoxTool?.abort();
    if (active !== 'picture' && pictureCrop) closeWordPictureCrop();
    if (active !== 'home' && wordEditing.painter.current) wordEditing.painter.set();
    if (active !== 'table' && active !== 'table-style' && wordTableBorderMode) setWordTableBorderMode();
  }
  function setWordTableBorderMode(mode?: WordTableBorderMode): void {
    ops.clearBorder();
    context.formatBar?.();
    if (mode) cancelWordObjectBox();
    wordTableBorderMode = mode;
    if (mode) documentRoot.dataset.wordTableBorderTool = mode;
    else delete documentRoot.dataset.wordTableBorderTool;
    scheduleRibbon();
  }
  // Tab changes can come from a key, an overflow menu or a contextual command.
  ribbon.addEventListener('word-tab-change', leaveWordTool, { signal: context.lifetime });
  ribbon.addEventListener('keydown', event => {
    if (event.key !== 'Escape' || event.defaultPrevented || event.isComposing || !grouping.boxActive()) return;
    event.preventDefault();
    cancelWordObjectBox();
    documentRoot.focus({ preventScroll: true });
  }, { signal: context.lifetime });
  function placeWordTextBox(vertical=false,drawing?:WordPlacementDrawing,repeat=false): void {
    const mode = drawing ? text(drawing.kind) : vertical?'vertical':'horizontal';
    if (wordBoxTool) {
      const same = !drawing && documentRoot.dataset.wordPlaceTextBox === mode;
      wordBoxTool.abort();
      if (same) return;
    }
    const viewSignal = context.paintSignal;
    if (!wordEditable() || !viewSignal) return;
    context.formatBar?.();
    closeWordPictureCrop();
    wordEditing.painter.set();
    app.popups.closeAll();
    cancelWordObjectBox();
    const controller = wordBoxTool = new AbortController();
    controller.signal.addEventListener('abort', () => { wordBoxTool = undefined; }, { once: true });
    beginWordPlacement({
      root: documentRoot, controller, viewSignal, vertical, ...optionalField('drawing', drawing), mode, repeat,
      label: local, anchorAt, preview: wordShapePreview,
      table: (afterParagraphId, columnWidth, rowHeight, indent) => app.act(async () => {
        const firstParagraphId = newWordParagraphId();
        await context.write({ command: { kind: 'word.insertTable', rows: 1, columns: 1,
          afterParagraphId, firstParagraphId, tableSizing: 'fixed', columnWidth, rowHeight, indent } },
          { after: wordParagraphSelection(firstParagraphId, 0, 0) });
        if (context.lifetime.aborted || !wordEditable() || wordTarget.paragraph?.id !== firstParagraphId) return;
        officeRibbon.activate('table');
        setWordTableBorderMode('draw');
      }),
      commit: change => app.act(async () => {
        await context.write(change);
        if (context.lifetime.aborted || !wordEditable()) return;
        const canvasId = 'canvasId' in change.command ? text(change.command.canvasId) : '';
        if (canvasId && !repeat) {
          const frame = documentRoot.querySelector<HTMLElement>('[data-word-canvas][data-word-group-member="' + CSS.escape(canvasId) + '"]');
          if (frame) {
            context.selection.selectWord(frame);
            const child = [...frame.querySelectorAll<HTMLElement>('[data-word-group-child]')].at(-1);
            if (child?.dataset.wordGroupChild) grouping.chooseChild(frame, child.dataset.wordGroupChild, false);
          }
        }
        if (repeat && !wordBoxTool) placeWordTextBox(vertical, drawing, true);
      }),
    });
  }

  return {
    grouping, anchorAt, placePictureTools,
    pen: wordTablePen, preview: previewTableBorder,
    get borderMode() { return wordTableBorderMode },
    setBorder: setWordTableBorderMode, toggleBox: toggleWordRectangle, cancelBox: cancelWordObjectBox,
    get placing() { return !!wordBoxTool },
    get crop() { return pictureCrop },
    closeCrop: closeWordPictureCrop, startCrop: startWordPictureCrop, applyCrop: applyWordPictureCrop,
    placeTextBox: placeWordTextBox,
  };
}
