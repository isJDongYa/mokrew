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
import { readView } from '@mokrew/document/ui/document-results';
import { isList, object as obj, numeric as number, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import type { ChartElement } from '@mokrew/document/drawing/slide-chart-scene';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { rememberSlideDrawingPreset } from './slide-shape-picker.js';
import { clearsFinal, finalPresentation } from './slide-local-review.js';
import type { SlideEditorHost, SlideEditorCursor, SlideEditorDocument } from './slide-editor-host.js';
import type { createSlideSelection, SlideNativeSelection } from './slide-selection.js';
import type { createSlideTextRecovery, SlideTextSource } from './slide-text-recovery.js';
import type { FailedSlideText, SlideTextBoxBounds, SlideTextRange } from './slide-text-drafts.js';
import { slideTargets } from './slide-canvas-controls.js';
import type { SlideTextEntry } from './slide-inline-text.js';
import type { SlideMasterSelection } from './slide-master-view.js';
import type { SlideNavigationEdit } from './slide-navigation.js';

// Only a slide number gets its displayed text from the document, not the command.
export function slideReplacementEnd(command: Fields, presentation: Fields, slideIndex: number) {
  const token = obj(command.token);
  const first = obj(presentation.properties).firstSlideNumber;
  const inserted = command.kind === 'presentation.replaceTextRange' ? text(command.text)
    : token.kind === 'slideNumber' ? String((typeof first === 'number' ? first : 1) + slideIndex) : text(token.text);
  return number(obj(command.range).start) + inserted.length;
}

export type SlideEditOptions = {
  slideNavigation?: SlideNavigationEdit;
  editInsertedTable?: boolean;
  slideTextSource?: SlideTextSource;
  slidePlacementBefore?: SlideNativeSelection;
};

type SlideTextPlacement = {
  shape: Fields & { id: string };
  slideId: string;
  bounds: SlideTextBoxBounds;
  before: SlideNativeSelection;
  pageChoice: number;
  selectionChoice: number;
  recovery?: FailedSlideText;
};

// Live selection shared by the command, clipboard and search controllers.
// Shape IDs preserve their selection order, independently of drawing order.
export type SlideCursor = {
  slide: number;
  pageChoice: number;
  selectionChoice: number;
  shapes: string[];
  cell: string | undefined;
  cellEnd: string | undefined;
  chart: ChartElement | undefined;
  range?: SlideTextRange;
  placement?: SlideTextPlacement;
  diagram?: { slideId: unknown; shapeId: unknown; nodeId: string };
  currentSlide(): Fields;
  currentSlideSurface(): HTMLElement | null;
  openPage(index: number): void;
};

type HistoryTargets = {
  recovery: ReturnType<typeof createSlideTextRecovery>;
  slideFocus: ReturnType<typeof createSlideSelection>;
  panes: { master?: SlideMasterSelection };
  slideCellEditors: WeakMap<HTMLElement, (range?: SlideTextEntry) => void>;
  setSlideSelection(ids: string[], surface: Element | null, cell?: string, cellEnd?: string): void;
  switchSlideMaster(path: string): void;
  stopPreview(): void;
};

export function createSlideEditHistory(session: SlideEditorHost, cursor: SlideEditorCursor, targets: HistoryTargets) {
  const { app, scope, lifetime } = session;
  const local = (label: Caption) => officeLabel(app, label);
  const { documentRoot, currentSlide, currentSlideSurface } = cursor;
  const { recovery, slideFocus, panes, setSlideSelection, slideCellEditors, switchSlideMaster, stopPreview } = targets;
  let lastAccepted = -1;
  let retrySave = false;
  const masterChanges = new Map<number, { before: string; after: string }>();

  function observeRevision(state: SlideEditorDocument): void {
    if (state.revision < Number(documentRoot.dataset.currentDocumentRevision ?? -1)) return;
    documentRoot.dataset.currentDocumentRevision = String(state.revision);
    if (state.astRevision !== undefined) documentRoot.dataset.currentAstRevision = String(state.astRevision);
  }

  // The transaction revision may advance after a failed disk write. A retry
  // can use the new revision only when the file and editable AST still agree.
  async function saveRevision<T extends SlideEditorDocument>(source: T, write: (revision: number) => Promise<T>) {
    try {
      let revision = Math.max(source.revision, lastAccepted);
      if (retrySave) {
        const expected = revision;
        const state = readView(await app.api('document.status', scope));
        if (state.revision !== expected && (state.revision < expected || source.astRevision === undefined
            || state.astRevision !== source.astRevision || state.cursor !== source.cursor || state.cleanCursor !== source.cleanCursor
            || state.path !== source.path || state.version !== source.version || state.mode !== source.mode || state.dirty !== source.dirty)) {
          throw new Error(local(['当前文档版本已变化，请重新读取', 'The presentation changed. Reload it before saving.']));
        }
        revision = state.revision;
      }
      const saved = await write(revision);
      retrySave = false;
      lastAccepted = saved.revision;
      observeRevision(saved);
      return saved;
    } catch (error) {
      retrySave = true;
      throw error;
    }
  }

  function mountedPage() {
    return documentRoot.querySelector('.slide-surface[data-document-page="' + (cursor.slide + 1) + '"]');
  }

  function restoreMaster(design: Fields, master: SlideMasterSelection, mutation: Fields,
    direction: unknown, previousCursor: number, nextCursor: number) {
    const model = obj(session.snapshot.presentation);
    const before = master.partPath;
    const changed = direction === 'undo' ? masterChanges.get(previousCursor)?.before
      : direction === 'redo' ? masterChanges.get(nextCursor)?.after : undefined;
    const masters = list(model.masters), layouts = list(model.layouts);
    let after = changed;
    if (!direction) {
      for (const key of masterChanges.keys()) if (key >= nextCursor) masterChanges.delete(key);
      const kind = text(mutation.kind);
      const added = (name: string, items: Fields[]) => items.find(item =>
        !list(design[name]).some(older => older.partPath === item.partPath));
      if (kind === 'presentation.addSlideMaster' || kind === 'presentation.duplicateSlideMaster') {
        after = text(added('masters', masters)?.partPath);
      } else if (kind === 'presentation.addSlideLayout') after = text(added('layouts', layouts)?.partPath);
      else if (kind === 'presentation.deleteSlideLayout') {
        after = text(obj(list(design.layouts).find(l => l.partPath === before)?.master).partPath);
      } else if (kind === 'presentation.deleteSlideMaster') after = text(masters[0]?.partPath);
      if (after) masterChanges.set(nextCursor, { before, after });
    }
    if (after && after !== before && [...masters, ...layouts].some(item => item.partPath === after)) {
      switchSlideMaster(after);
      documentRoot.closest('.office-workspace')?.querySelector<HTMLElement>('.office-master-nav [aria-current=page]')
        ?.scrollIntoView({ block: 'nearest' });
    }
  }

  function focusSlideTableCell(table: Fields, surface: Element | null, row: number, column: number, edit = false): void {
    const rows = list(table.rows);
    const atRow = Math.min(row, rows.length - 1);
    const atColumn = Math.min(column, list(table.columns).length - 1);
    const cell = rows.flatMap(item => list(item.cells)).find(item => !item.horizontalMerge && !item.verticalMerge
      && number(item.row) <= atRow && atRow < number(item.row) + Math.max(1, number(item.rowSpan))
      && number(item.column) <= atColumn && atColumn < number(item.column) + Math.max(1, number(item.columnSpan)));
    const id = text(cell?.id);
    setSlideSelection([text(table.id)], surface, id || undefined);
    const target = id ? surface?.querySelector<HTMLElement>('[data-slide-cell="' + CSS.escape(id) + '"]') : undefined;
    target?.focus({ preventScroll: true });
    if (edit && target) slideCellEditors.get(target)?.();
  }

  function restoreTable(mutation: Fields, shapes: ReturnType<typeof slideTargets>, previousTableCell: string | undefined, moved: boolean) {
    const table = shapes.find(({ shape }) => shape.id === mutation.shapeId)?.shape;
    if (!table) return;
    if (/^presentation\.(?:insert|delete)Table(?:Row|Column)$/u.test(text(mutation.kind))) {
      const [priorRow, priorColumn] = (previousTableCell ?? '').split(':').slice(-2).map(Number);
      const rowChange = text(mutation.kind).endsWith('Row');
      const reference = rowChange ? mutation.referenceRowId ?? mutation.rowId : mutation.referenceColumnId ?? mutation.columnId;
      const position = Number(text(reference).split(':').at(-1)) + Number(mutation.position === 'after');
      if (Number.isFinite(position)) {
        focusSlideTableCell(table, mountedPage(), rowChange ? position : priorRow || 0, rowChange ? priorColumn || 0 : position);
      }
    } else if (moved && mutation.kind === 'presentation.splitTableCell'
      && mutation.rows && mutation.columns && cursor.cell === mutation.cellId) {
      const [row, col] = text(mutation.cellId).split(':').slice(-2).map(Number);
      if (row === undefined || col === undefined) return;
      const lastRow = list(table.rows)[row + number(mutation.rows) - 1];
      const end = text(list(lastRow?.cells)[col + number(mutation.columns) - 1]?.id);
      if (end && end !== cursor.cell) setSlideSelection(cursor.shapes, currentSlideSurface(), cursor.cell, end);
    } else if (mutation.kind === 'presentation.mergeTableCells') {
      const coordinates = (value: unknown) => text(value).split(':').slice(-2).map(Number);
      const [startRow, startCol] = coordinates(mutation.startCellId);
      const [endRow, endCol] = coordinates(mutation.endCellId);
      if (startRow === undefined || startCol === undefined || endRow === undefined || endCol === undefined) return;
      focusSlideTableCell(table, mountedPage(), Math.min(startRow, endRow), Math.min(startCol, endCol));
    }
  }

  // Capture selection before queueing. Compare drawing identities against
  // the current projection when this write reaches the head of the queue.
  function beginEdit(data: Fields & SlideEditOptions) {
    stopPreview();
    const { slideNavigation, slidePlacementBefore, slideTextSource, editInsertedTable, ...request } = data;
    const expected = session.document?.revision;
    const mutation = obj(request.command);
    const pageChoice = cursor.pageChoice;
    const selectionChoice = cursor.selectionChoice;
    const beforeSlide = !data.direction ? slidePlacementBefore ?? slideFocus.capture(Boolean(slideNavigation)) : undefined;
    const design = panes.master && obj(session.snapshot.presentation);
    return function prepare() {
      const source = session.document;
      if (source?.mode !== 'edit') {
        if (slidePlacementBefore || slideTextSource) {
          throw new Error(local(['幻灯片当前不可编辑，可继续编辑或复制草稿', 'The slide is unavailable for editing. Resume or copy the draft.']));
        }
        return;
      }
      if (!data.direction && finalPresentation(cursor.presentation) && !clearsFinal(mutation)) {
        throw new Error(local(['文稿已定稿，请先恢复编辑。', 'Resume editing before changing a final presentation.']));
      }
      if (slideTextSource && (expected !== source.revision || Number(documentRoot.dataset.currentDocumentRevision) > source.revision)) {
        return session.read().then(current => {
          if (current.document.mode !== 'edit' || !recovery.matches(obj(current.content.presentation), slideTextSource)) {
            throw new Error(local(['原文字已更新，可恢复或复制草稿', 'The original text changed. Recover or copy the draft.']));
          }
          return stage(current.document.revision);
        });
      }
      // Saving can advance the revision while the focused notes pane keeps
      // its projection. The runtime still checks every source paragraph.
      if (mutation.kind === 'presentation.setNotesText' && isList(mutation.expectedParagraphTexts)) {
        return stage(Math.max(source.revision, lastAccepted));
      }
      const usesCommittedRange = ['presentation.formatTextRange', 'presentation.setTextHyperlink', 'presentation.replaceTextRange', 'presentation.setShapeTextCharacters', 'presentation.insertTextToken',
        'presentation.clearTextFormatting', 'presentation.setParagraphProperties', 'presentation.setTextBoxProperties'].includes(text(mutation.kind));
      const usesCurrentGeometry = mutation.kind === 'presentation.nudgeShapes'
        || mutation.kind === 'presentation.setShapeTransform' && typeof mutation.transformProperty === 'string';
      return stage(data.direction || usesCommittedRange || usesCurrentGeometry ? source.revision : expected);
    };

    function stage(revision: number | undefined) {
      const beforeGroup = mutation.kind === 'presentation.ungroupShape'
        ? slideTargets(list(currentSlide().elements)).find(({ shape }) => shape.id === mutation.shapeId)
        : undefined;
      const copyingDrawings = mutation.kind === 'presentation.duplicateShapes';
      const pictureBatch = mutation.kind === 'document.batch' &&
        !!list(mutation.commands).length && list(mutation.commands).every(command =>
          command.kind === 'presentation.addImage' && command.slideId === currentSlide().id);
      const addsDrawing = copyingDrawings || ['presentation.pasteShapes', 'presentation.addTextShape', 'presentation.addShape', 'presentation.addConnector',
        'presentation.addImage', 'presentation.addTable', 'presentation.addAttachment',
        'presentation.addVideo', 'presentation.addAudio'].includes(text(mutation.kind))
        || mutation.kind === 'presentation.processPictures' && mutation.mode === 'stitch';
      let beforePaste: Set<unknown> | undefined;
      if (pictureBatch || addsDrawing && mutation.slideId === currentSlide().id) {
        const drawings = list(currentSlide().elements);
        beforePaste = new Set(copyingDrawings ? slideTargets(drawings).map(({ shape }) => shape.id) : drawings.map(shape => shape.id));
      }
      const beforeSlideInsert = (mutation.kind === 'presentation.addSlide' || slideNavigation?.kind === 'copy' || slideNavigation?.kind === 'insert')
        ? new Set(list(obj(session.snapshot.presentation).slides).map(page => page.id)) : undefined;
      const previousTableCell = cursor.cell;
      function accepted(previousCursor: number, update: SlideEditorDocument) {
        lastAccepted = update.revision;
        if (update.cursor !== previousCursor && ['presentation.addShape', 'presentation.addConnector'].includes(text(mutation.kind))) {
          rememberSlideDrawingPreset(text(mutation.preset));
        }
        updateTextRange(mutation);
        if (!cursor.currentSlideInlineEditor()) return false;
        observeRevision(update);
        app.markTabDirty(session.tab, update.dirty || recovery.hasDraft);
        return true;
      }
      function afterRender(previousCursor: number, update: SlideEditorDocument) {
        const movedSlideCursor = update.cursor !== previousCursor;
        const currentSlideIntent = !lifetime.aborted && pageChoice === cursor.pageChoice && selectionChoice === cursor.selectionChoice;
        if (movedSlideCursor && design && panes.master && !lifetime.aborted) {
          restoreMaster(design, panes.master, mutation, data.direction, previousCursor, update.cursor);
        }
        if (movedSlideCursor && data.direction && currentSlideIntent && !panes.master) {
          const anchor = slideFocus.history.restore(data.direction, previousCursor, update.cursor);
          if (anchor) slideFocus.restore(anchor, true);
        }
        if (movedSlideCursor && currentSlideIntent) {
          if (slideNavigation) slideFocus.finishNavigation(slideNavigation, beforeSlide?.thumbnails, beforeSlideInsert);
          else if (beforeSlideInsert && currentSlide().id === beforeSlide?.slideId) {
            const pages = list(obj(session.snapshot.presentation).slides);
            const index = pages.findIndex(page => !beforeSlideInsert.has(page.id));
            if (index >= 0) cursor.openPage(index + 1);
          }
        }
        if (currentSlideIntent && (pictureBatch || mutation.slideId === currentSlide().id)) {
          const shapes = slideTargets(list(currentSlide().elements));
          const ids = isList(mutation.shapeIds) ? new Set(mutation.shapeIds) : undefined;
          const grouped = mutation.kind === 'presentation.groupShapes' && ids
            ? shapes.find(({ shape }) => shape.type === 'group' && list(shape.children).length === ids.size
              && list(shape.children).every(child => ids.has(child.id)))?.shape
            : undefined;
          const merged = movedSlideCursor && mutation.kind === 'presentation.mergeShapes' ? [...ids ?? []].map(text)[0] : undefined;
          const replacedPlaceholder = movedSlideCursor && text(mutation.placeholderId);
          if (grouped || beforeGroup || beforePaste && (!copyingDrawings || movedSlideCursor) || replacedPlaceholder || merged) {
            const surface = mountedPage();
            let after: string[];
            if (merged) after = [merged];
            else if (replacedPlaceholder) after = [replacedPlaceholder];
            else if (grouped) after = [text(grouped.id)];
            else if (beforeGroup) {
              after = list(beforeGroup.shape.children).map(child => {
                const parent = shapes.find(({ shape }) => shape.id === child.id)?.parent;
                return text(parent?.groupCompensation && parent.id !== beforeGroup.parent?.id ? parent.id : child.id);
              });
            } else if (copyingDrawings) {
              after = shapes.filter(({ shape, parent }) => !beforePaste?.has(shape.id) && (!parent || beforePaste?.has(parent.id)))
                .map(({ shape }) => text(shape.id));
            } else {
              after = list(currentSlide().elements).filter(shape => !beforePaste?.has(shape.id)).map(shape => text(shape.id));
            }
            const newTable = mutation.kind === 'presentation.addTable' && after.length === 1
              ? shapes.find(({ shape }) => shape.id === after[0] && shape.type === 'table')?.shape : undefined;
            if (newTable) {
              focusSlideTableCell(newTable, surface, 0, 0, editInsertedTable === true);
            } else setSlideSelection(after, surface);
            if ((grouped || beforeGroup || copyingDrawings || replacedPlaceholder && !newTable || slidePlacementBefore || merged) && after[0]) {
              surface?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(after[0]) + '"]')?.focus({ preventScroll: true });
            }
          }
          if (cursor.shapes.includes(text(mutation.shapeId))) restoreTable(mutation, shapes, previousTableCell, movedSlideCursor);
        }
        if (movedSlideCursor && !data.direction) {
          slideFocus.history.record(update.cursor, beforeSlide, currentSlideIntent ? slideFocus.capture() : beforeSlide);
        }
      }
      return { request, revision, accepted, afterRender };
    }
  }

  function updateTextRange(mutation: Fields) {
    const range = cursor.range;
    if (!range || range.shapeId !== mutation.shapeId || range.slideId !== mutation.slideId) return;
    if (mutation.kind !== 'presentation.insertTextToken' && mutation.kind !== 'presentation.replaceTextRange') return;
    const start = slideReplacementEnd(mutation, cursor.presentation, cursor.slide);
    cursor.range = { ...range, start, end: start };
  }

  return {
    beginEdit, saveRevision, observeRevision,
    savedAt(state: SlideEditorDocument) { return !state.dirty && state.revision === lastAccepted },
  };
}
