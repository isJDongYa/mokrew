import { wordGroupSelection } from './word-grouping.js';
import { wordPictureCrop } from './word-picture.js';
import { wordTableBorderPreview } from './word-table-border-panel.js';
import { wordCellRange } from './word-table-selection.js';
import { beginWordPlacement, wordAnchorParagraphAt } from './word-placement.js';
import type { WordEditingContext, createWordEditing } from './word-editing.js';
import { stringValue as text, type Fields } from '@mokrew/contracts/field-values';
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
  const command = (command: Fields) => app.act(() => context.write({ command }));
  const local = (caption: Caption) => officeLabel(app, caption);
  const grouping = wordGroupSelection(documentRoot, active => {
    syncRibbon();
    if (active) {
      const ids=grouping.ids();
      officeRibbon.activate(ids.length===1 && wordPictures.has(ids[0]!)?'picture':'word-shapes');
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
  // Position in viewport pixels so zoom and horizontal scrolling do not hide the four actions.
  function placePictureTools(frame: HTMLElement) {
    const box = frame.getBoundingClientRect(), viewport = documentRoot.getBoundingClientRect();
    const left = viewport.left + 5, right = viewport.left + documentRoot.clientWidth - 5;
    const top = viewport.top + 5, bottom = viewport.top + documentRoot.clientHeight - 5;
    const onLeft = box.right + 31 > right && box.left - 31 >= left;
    const x = onLeft ? box.left - 31 : Math.max(left, Math.min(box.right + 9, right - 22));
    const y = Math.min(bottom - 100, Math.max(top,box.top - 14));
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
    const active = event.detail;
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
  function placeWordTextBox(vertical=false,drawing?:Fields): void {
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
      root: documentRoot, controller, viewSignal, vertical, drawing, mode,
      label: local, anchorAt, commit: change => app.act(() => context.write(change)),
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
