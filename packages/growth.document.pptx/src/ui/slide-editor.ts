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
import { choice, either, finite, optional, reader, shape, text as stringCheck } from '@mokrew/contracts/response-checks';
import { readDocumentAsset, readView } from '@mokrew/document/ui/document-results';
import { createSlideFileMenu } from './slide-file-menu.js';
import { createSlideWorkspace } from './slide-workspace.js';
import type { SlideEditorDocument as View, SlideEditorCursor, SlideEditorHost, SlidePanelState } from './slide-editor-host.js';
import { requestDocumentPassword } from '@mokrew/document/ui/document-protection';
import { pptxModifyPasswordRequiredCode } from '@mokrew/contracts/presentation-protection';
import { blurOfficeInput } from '@mokrew/document/ui/office-workbench';
import { createSlideReferences } from './slide-conversation.js';
import { createSlideProjection } from './slide-projection.js';
import { createSlideEditHistory, slideReplacementEnd } from './slide-edit-history.js';
import { createSlideActivity } from './slide-activity.js';
import { element, type Anchor } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { openSelectionReview } from '@mokrew/document/ui/office-selection-review';
import { downloadFile, safeFilename } from '@mokrew/workbench/ui/download';
import { omitUndefined, optionalField, itemAt, isList, object as obj, numeric as number, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { chartElementKey, type ChartElement } from '@mokrew/document/drawing/slide-chart-scene';
import { pointerSurfaceDeactivated } from '@mokrew/workbench/ui/pointer-gesture';
import { officeArchive } from '@mokrew/document/ui/office-print';
import { slideTextOffset, sameSlideTextRange } from './slide-canvas-text.js';
import { createSlideOutput } from './slide-output.js';
import { createSlideInspector } from './slide-inspector.js';
import { createSlideCanvasMenus } from './slide-canvas-menus.js';
import { mountSlideFocus } from './slide-focus.js';
import { createSlideEditorPreview } from './slide-editor-preview.js';
import { createSlideSelection } from './slide-selection.js';
import { createSlideDrawingTools } from './slide-drawing-tools.js';
import { createSlideOperations } from './slide-operations.js';
import { createSlideClipboardSelection } from './slide-clipboard-selection.js';
import { createSlideTextRecovery } from './slide-text-recovery.js';
import { createSlidePlayer, slideDimensions } from './slide-player.js';
import { createSlideSearch } from './slide-search.js';
import type { FailedSlideText, SlideTextBoxBounds } from './slide-text-drafts.js';
import { attachSlideRibbon } from './slide-ribbon-settings.js';
import { openSlideMediaTrim } from './slide-media-trim.js';
import { selectSlideAudience } from './slide-presenter.js';
import { openSlideRecording } from './slide-recording.js';
import { openSlideCountdown } from './slide-show-timer.js';
import { createSlideTextEditing } from './slide-text-editing.js';
import { openSlideTimingInspection } from './slide-timing-inspection.js';
import { slideReadingText, slideSpelling } from './slide-review.js';
import { createSlidePictureEditing } from './slide-picture-editing.js';
import { pickSlidePixel } from './slide-color-picker.js';
import { slideDisplayPicker } from './slide-show-controls.js';
import type { slideShowAudio } from './office-slide-media.js';
import { slidesRibbon } from './office-slides.js';
import { mountSlideAnimationMarkers } from './slide-animation-pane.js';
import { mountSlideCanvasHover, mountSlideCanvasSelection, mountSlideCanvasTouch, slideGroupTarget, slideParentGroup, slideTargets, type SlideInspector } from './slide-canvas-controls.js';
import { mountSlideGrid, mountSlideGuides, mountSlideKeyboardNudge } from './slide-canvas-geometry.js';
import { mountSlideChartControls } from './slide-chart-controls.js';
import { openSlideChartData } from './slide-chart-data.js';
import { openSlideChartTool, type SlideChartTool } from './slide-chart-tools.js';
import { composeSlideComment, mountSlideCommentMarkers, slideComments, type SlideCommentTarget } from './slide-comments.js';
import { formatSlideTextSelection, type SlideInlineEditor, type SlideTextEntry } from './slide-inline-text.js';
import { openSlideContentPicker } from './slide-insert-pickers.js';
import { finalPresentation } from './slide-local-review.js';
import { presentationSystemMenu } from './slide-mac-menu.js';
import { slideMasterRibbon } from './slide-master-view.js';
import { createSlideAnimationEditing } from './slide-animation-editing.js';
import { mountSlideNotesPane } from './slide-notes-pane.js';
import { createSlideGeometryEditing } from './slide-geometry-editing.js';
import { openSlidePictureCompression } from './slide-picture-compression.js';
import { startSlidePictureCrop } from './slide-picture-crop.js';
import { openSlideNotesPage, openSlidePrintPreview } from './slide-print-view.js';
import { mountSlideSelectionFrame, slideDrawingLocations } from './slide-selection-transform.js';
import { paintSlideTableRange, selectedSlideTable, slideTableRange } from './slide-table-selection.js';
import type { TablePen } from './slide-table-tools.js';
import { createPresentationMedia } from './slide-media-frame.js';
import type { SlideAssetScope } from './slide-resources.js';
import { createSlideCanvas, mountSlideScene } from './slide-scene.js';
import { mountSlideEmbeddedObject } from './slide-embedded-object.js';
import { openSlideSource as openSlideSourceDialog } from './slide-source.js';

const readInsertSlide = reader(shape({
  kind: choice('presentation.addSlide'), sectionId: optional(either(stringCheck, choice(null))),
  position: optional(finite), layoutPartPath: optional(stringCheck),
}), 'PPTX slide insertion');

export function createPresentationEditor(session: SlideEditorHost) {
  const { app, tab, scope, lifetime, view, pictureUrl, display, displayKey, renderInspector, syncDisplay, content, load,
    syncFontWarning, read: get, apply: applyCommand, command,
    download: downloadDocumentResource } = session;
  const { host, documentRoot, navigation, navContent, properties, inspector, ribbon, reading, ruler,
    propertiesTitle, find } = session.panes;
  const { syncRibbon, scheduleRibbon, mode, undo, redo, officeRibbon, shortcutPrefix, fileCommands,
    referenceAction } = session.commands;
  const { tools, show, toggle, file: chooseFile } = view;
  const { id } = scope;
  const local = (caption: Caption) => officeLabel(app, caption);
  const savedSlide = app.storage(':document-slide:' + id);
  let slideMasterFocusReturn: string | undefined;
  let followSlideGuides = false;
  const panes: SlidePanelState = { inspector: 'properties' };
  let showSlideComments = true;
  let showSlideCommentDetails = false;
  const slideCommentSelection = { author: '', active: '', showResolved: true };
  const slideCommentMarkerStates = new WeakMap<HTMLElement, string>();
  let tablePivot: string | undefined;
  let ribbonSelection = '';
  let masterReturnTab = 'view';
  let ribbonInMaster = false;
  const slideChartControls = new WeakMap<HTMLElement, ReturnType<typeof mountSlideChartControls>>();
  let tablePen: TablePen | undefined;
  const slideTextEditors = new WeakMap<HTMLElement, (range?: SlideTextEntry) => void>();
  const slideInlineEditors = new WeakMap<HTMLElement, SlideInlineEditor>();
  const slideTextPreviews = new WeakMap<HTMLElement, { paragraphs: Fields[]; inheritedFormat?: Fields; render: (paragraphs: Fields[]) => void }>();
  const slideTextBoxPlacers = new WeakMap<HTMLElement, (bounds: SlideTextBoxBounds, recovery?: FailedSlideText) => void>();
  const slideCellEditors = new WeakMap<HTMLElement, (range?: SlideTextEntry) => void>();
  const slideCellTextFormats = new WeakMap<HTMLElement, Fields>();
  const slideHoverReset = new WeakMap<HTMLElement, () => void>();
  const slideSelectionFrames = new WeakMap<Element, ReturnType<typeof mountSlideSelectionFrame>>();
  let slideFormattingInput: { field: HTMLInputElement; valid: () => boolean } | undefined;
  let slideFormattingPopup: { dismiss: () => void; valid: () => boolean } | undefined;
  let slideChartDataPopup: { dismiss: () => void; valid: () => boolean } | undefined;
  let slideChartToolPopup: { dismiss: () => void; valid: () => boolean } | undefined;
  let closeSlideCrop: (() => void) | undefined;
  let displayPicker: HTMLSelectElement | undefined;
  let preferPresenter=false;
  const inkTargets=(all:boolean)=>(all?list(cursor.presentation.slides):[currentSlide()]).flatMap(page=>
    list(page.elements).filter(item=>item.type==='ink').map(item=>({
      kind:'presentation.deleteShape',slideId:text(page.id),shapeId:text(item.id),
    })));

  function slideRibbonControl(anchor?: HTMLElement, command?: string) {
    const replacement = command ? ribbon.querySelector<HTMLElement>('button[data-office-command-id="' + CSS.escape(command) + '"]:not(:disabled)') : null;
    const control = replacement ?? (anchor?.isConnected && !anchor.matches(':disabled') ? anchor : undefined);
    const action = control?.closest('[data-office-group="compact"]')?.querySelector<HTMLElement>('.office-group-trigger')
      ?? (control?.getClientRects().length && !control.closest('[inert]') ? control : undefined);
    return action;
  }
  function captureSlideOverlay(anchor?: HTMLElement) {
    const source = session.document;
    if (!source) return;
    const page = currentSlide().id;
    const pageChoice = cursor.pageChoice, selectionChoice = cursor.selectionChoice;
    const master = panes.master;
    const originTab = officeRibbon.activeTab();
    const command = anchor?.dataset.popupCommandId ?? anchor?.dataset.officeCommandId;
    const samePage = () => !lifetime.aborted && host.isConnected && !host.closest('[hidden]')
      && session.document?.id === source.id && session.document.mode === 'edit' && currentSlide().id === page
      && cursor.pageChoice === pageChoice && panes.master === master;
    const valid = () => samePage() && cursor.selectionChoice === selectionChoice;
    return {
      valid,
      check() {
        if (!valid()) throw new Error(local(['编辑目标已变化，请重新选择', 'The editing target changed. Select it again.']));
      },
      restoreFocus(acceptSelection = false, restoreTab = false) {
        if (!(acceptSelection ? samePage() : valid())) return;
        const surface = currentSlideSurface();
        const focused = window.document.activeElement;
        if (focused !== window.document.body && !(acceptSelection && (focused === surface || focused === documentRoot
          || focused?.matches('.office-active-object[data-slide-shape]') && surface?.contains(focused)))) return;
        if (restoreTab && officeRibbon.activeTab() !== originTab && ribbon.querySelector('[data-office-tab="' + CSS.escape(originTab) + '"]')) {
          officeRibbon.activate(originTab);
        }
        const action = slideRibbonControl(anchor, command);
        const target = action ?? surface?.querySelector<HTMLElement>('.office-active-object[data-slide-shape]') ?? surface ?? documentRoot;
        target.focus({ preventScroll: true });
      },
    };
  }

  function editSlideChartData(anchor: Anchor, chart: Fields): void {
    const target = captureSlideOverlay(anchor instanceof HTMLElement ? anchor : undefined);
    if (!target?.valid() || !session.document || cursor.shapes.length !== 1 || cursor.shapes[0] !== chart.id) return;
    const page = currentSlide();
    const revision = session.document.revision;
    const valid = () => target.valid() && session.document?.revision === revision;
    let applying = false;
    let dismiss: (() => void) | undefined;
    const popup = { valid: () => applying ? target.valid() : valid(), dismiss: () => dismiss?.() };
    slideChartDataPopup = popup;
    dismiss = openSlideChartData(tools, anchor, chart, {
      theme: obj(obj(page.theme).colors),
      restoreFocus: target.restoreFocus,
      closed: () => { if (slideChartDataPopup === popup) slideChartDataPopup = undefined },
      ...optionalField('apply', chart.editableData === true && list(chart.series).length || list(chart.plots).some(p=>p.editableValues) ? async changes => {
        if (!valid()) throw new Error(local(['图表已更新，请重新打开数据编辑区', 'The chart changed. Reopen its data editor.']));
        applying = true;
        try {
          await applyCommand({ command: { ...changes, kind: 'presentation.setChartData', slideId: text(page.id), shapeId: chart.id } });
        } finally { applying = false }
      } : undefined),
    });
  }

  function showSlideChartTool(anchor: HTMLElement, chart: Fields, tool: SlideChartTool): void {
    const target = captureSlideOverlay(anchor);
    if (!target?.valid() || !session.document || cursor.shapes.length !== 1 || cursor.shapes[0] !== chart.id) return;
    const page = currentSlide();
    const revision = session.document.revision;
    const valid = () => target.valid() && session.document?.revision === revision;
    let applying = false;
    let dismiss: (() => void) | undefined;
    slideChartToolPopup?.dismiss();
    const popup = { valid: () => applying ? target.valid() : valid(), dismiss: () => dismiss?.() };
    slideChartToolPopup = popup;
    dismiss = openSlideChartTool(app, anchor, tool, chart, cursor.chart, {
      theme: obj(obj(page.theme).colors),
      valid,
      closed: () => {
        if (slideChartToolPopup === popup) slideChartToolPopup = undefined;
        target.restoreFocus();
      },
      commit: async (kind, fields) => {
        if (!valid()) throw new Error(local(['图表已更新，请重新打开设置', 'The chart changed. Reopen its settings.']));
        applying = true;
        try {
          await applyCommand({ command: { ...fields, kind: 'presentation.' + kind, slideId: text(page.id), shapeId: chart.id } });
        } finally { applying = false }
      },
    });
  }
  function currentSlide(): Fields { return list(cursor.presentation.slides)[cursor.slide] ?? {} }
  function openSlideSource(anchor: HTMLElement, kind: 'comparison' | 'design' | 'template' | 'slides') {
    const target = captureSlideOverlay(anchor);
    if (!target || !session.document || !session.signal) return;
    const revision = session.document.revision;
    const expected = slideOperations.pages.roster().signature;
    openSlideSourceDialog(anchor, kind, {
      app, target, revision, signal: session.signal, lifetime,
      deck: cursor.presentation, page: currentSlide(), position: cursor.slide + 1,
      get document() { return session.document },
      read: get, choose: chooseFile, assets: presentationMedia.resources.assets,
      render: (deck, page, assets) => slideSurface(deck, page, true, undefined, createSlideCanvas(app, deck, page), undefined, assets),
      select: (page, id) => revealShape(page, revision, id),
      apply: command => applyCommand({ command }),
      insert: command => slideOperations.pages.edit([command], expected, { kind: 'insert' }, revision),
    });
  }
  function importSlidesFromFile(anchor: HTMLElement, template = false): void {
    openSlideSource(anchor, template ? 'template' : 'slides');
  }

  // A ribbon click can keep the caret in an about-to-be-deleted shape.
  // Finish the edit before taking the deletion revision. Otherwise the
  // draft guard keeps the previous surface mounted after the AST changes.
  async function settleSlideDeletion(): Promise<void> {
    const editor = currentSlideInlineEditor();
    if (editor?.composing()) throw new Error(local(['请先完成文字输入', 'Finish composing text before deleting an object']));
    if (editor || slideRecovery.pending) await cursor.flush();
    else await session.pending;
  }

  function toggleSlideInspector(kind: SlideInspector): void {
    display.properties = panes.inspector !== kind || !show('properties');
    panes.inspector = kind;
    if (kind === 'objects' && display.properties) slidePanels.revealObjects();
    localStorage.setItem(displayKey, JSON.stringify(display));
    syncDisplay();
    syncRibbon();
    if (session.document?.mode === 'read') renderInspector();
  }

  function deactivateSlideInteractions(surface: HTMLElement | null | undefined): void {
    slideKeyboardNudge.finish();
    slideSearch.clear();
    slideTools.stopTable();
    slideGeometry.clear();
    surface?.dispatchEvent(new Event(pointerSurfaceDeactivated));
    slidePanels?.deactivate();
    slidePreview.stop();
    slideTextEditing?.dismissTools();
    closeSlideCrop?.();
    slideFormattingPopup?.dismiss();
    slideFormattingPopup = undefined;
  }

  function paintSlideCommentMarkers(surface: HTMLElement, item: Fields, page: number): void {
    const state = JSON.stringify([item.id, session.document?.revision, slideCommentSelection]);
    if (slideCommentMarkerStates.get(surface) === state) return;
    slideCommentMarkerStates.set(surface, state);
    mountSlideCommentMarkers(app, surface, item, page, slideCommentSelection, (key, page, target) => {
      if (properties.hidden || panes.inspector !== 'comments') toggleSlideInspector('comments');
      locateSlideComment(key, page, target, true);
    });
  }

  function syncSlideCommentMarkers(): void {
    const visible = session.document && !panes.master
      && (session.document.mode === 'edit' || panes.inspector === 'comments' && !properties.hidden);
    documentRoot.toggleAttribute('data-slide-comment-markers', visible && (showSlideComments || showSlideCommentDetails));
    documentRoot.toggleAttribute('data-slide-comment-details',visible && showSlideCommentDetails);
    documentRoot.toggleAttribute('data-slide-hide-pins',!showSlideComments);
    if (!visible) return;
    const slides = list(cursor.presentation.slides);
    for (const surface of documentRoot.querySelectorAll<HTMLElement>('.slide-surface[data-document-page]')) {
      const page = Number(surface.dataset.documentPage);
      const item = slides[page - 1];
      if (item && surface.dataset.slideId === item.id) paintSlideCommentMarkers(surface, item, page);
    }
  }

  function locateSlideComment(key: string, page: number, { shapeId, range }: SlideCommentTarget, focusCard = false): void {
    slideCommentSelection.active = key;
    if (cursor.slide !== page - 1) view.navigate(page);
    const surface = documentRoot.querySelector<HTMLElement>(`.slide-surface[data-document-page="${page}"]`);
    const id = shapeId && CSS.escape(shapeId);
    const target = id ? surface?.querySelector<HTMLElement>(`[data-slide-text-object="slide:${id}"]`) : undefined;
    if (target && shapeId) {
      if (session.document?.mode === 'edit') {
        selectSlideShape(target, undefined);
        const slideId = text(currentSlide().id);
        if (range && slideId) {
          cursor.range = { slideId, shapeId, ...range };
          slideFocus.paintText();
        }
      }
      if (!focusCard) {
        if (!target.hasAttribute('tabindex')) target.tabIndex = -1;
        target.focus({ preventScroll: true });
      }
      target.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    } else if (session.document?.mode === 'edit' && surface) {
      setSlideSelection([], surface);
    }
    if (session.document?.mode === 'edit') syncRibbon();
    else renderInspector();
    const card = inspector.querySelector<HTMLElement>('[data-slide-comment="' + CSS.escape(key) + '"]');
    card?.scrollIntoView({ block: 'nearest' });
    if (focusCard) card?.focus({ preventScroll: true });
  }

  function switchSlideMaster(partPath?: string): void {
    slideMasterFocusReturn = partPath === undefined && panes.master ? text(currentSlide().id) || undefined : undefined;
    if (partPath === undefined) delete panes.master;
    else panes.master = { partPath };
    content();
  }
  function slideFormattingTargetKey(): string | undefined {
    if (lifetime.aborted || session.document?.mode !== 'edit' || panes.master) return;
    return JSON.stringify([cursor.pageChoice, cursor.selectionChoice, currentSlide().id, cursor.placement?.shape.id]);
  }
  function slideFormattingInputActive(): boolean {
    return Boolean(slideFormattingInput && window.document.activeElement === slideFormattingInput.field && slideFormattingInput.valid());
  }

  function currentSlideSurface(): HTMLElement | null {
    return documentRoot.querySelector<HTMLElement>('.slide-surface[data-document-page="' + (cursor.slide + 1) + '"]:not([hidden])');
  }

  function activeSlideCell(): HTMLElement | undefined {
    return cursor.cell ? currentSlideSurface()?.querySelector<HTMLElement>('[data-slide-cell="' + CSS.escape(cursor.cell) + '"]') ?? undefined : undefined;
  }
  function focusCurrentSlide(surface: HTMLElement | null): void {
    const primary = cursor.shapes.at(-1);
    const activeShape = primary ? surface?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(primary) + '"]') : null;
    (activeSlideCell() ?? activeShape ?? surface ?? documentRoot).focus({ preventScroll: true });
  }

  function currentSlideInlineEditor(shapeId?: string, cellId?: string): SlideInlineEditor | undefined {
    const surface = currentSlideSurface();
    const within = shapeId ? surface?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(shapeId) + '"]') : surface;
    const selector = cellId ? '[data-slide-cell="' + CSS.escape(cellId) + '"][data-slide-inline-editor]'
      : shapeId ? ':scope > [data-slide-inline-editor]' : '[data-slide-inline-editor]';
    const editor = within?.querySelector<HTMLElement>(selector);
    return editor ? slideInlineEditors.get(editor) : undefined;
  }
  function resumeSlideProjection(): void {
    if (!session.document || Number(documentRoot.dataset.currentDocumentRevision) <= session.document.revision) return;
    app.act(session.watch);
  }
  async function renderSlidePage(base: Fields, item: Fields, thumbnail: boolean | 'companion', paper: HTMLElement,
    signal: AbortSignal, revision: number, astRevision?: number, navigate?: (index: number) => void): Promise<void> {
    delete paper.dataset.documentRevision;
    delete paper.dataset.astRevision;
    if (astRevision !== undefined) paper.dataset.projectedAstRevision = String(astRevision);
    const work = presentationMedia.resources.assets(signal, revision, astRevision, undefined, thumbnail !== 'companion');
    slideSurface(base, item, thumbnail, undefined, paper, navigate, work);
    if (!thumbnail && paper.dataset.documentPage) {
      slideCommentMarkerStates.delete(paper);
      paintSlideCommentMarkers(paper, item, Number(paper.dataset.documentPage));
    }
    await work.ready();
    paper.dataset.documentRevision = String(revision);
    if (astRevision !== undefined) paper.dataset.astRevision = String(astRevision);
    if (!thumbnail && paper === currentSlideSurface()) {
      slideAnimations.path();
      slideRecovery.restore(paper);
      if (slideMasterFocusReturn === item.id && !panes.master && session.document?.mode === 'edit' && !signal.aborted) {
        slideMasterFocusReturn = undefined;
        if (window.document.activeElement === window.document.body) focusCurrentSlide(paper);
      }
    }
  }
  function nextSlideSelection(key: string, additive: boolean): string[] {
    if (!additive) return [key];
    return cursor.shapes.includes(key) ? cursor.shapes.filter(id => id !== key) : [...cursor.shapes, key];
  }
  function startSelectedSlideCrop(): void {
    if (session.document?.mode !== 'edit' || panes.master || cursor.shapes.length !== 1 || !session.signal) return;
    const item = currentSlide();
    const shape = slideTargets(list(item.elements)).find(({ shape }) => shape.id === cursor.shapes[0])?.shape;
    const surface = documentRoot.querySelector<HTMLElement>('.slide-surface[data-document-page="' + (cursor.slide + 1) + '"]:not([hidden])');
    const node = shape && surface?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(text(shape.id)) + '"]');
    if (shape?.type !== 'image' || !node || !surface) return;
    closeSlideCrop?.();
    closeSlideCrop = startSlidePictureCrop(app, node, surface, item, shape, session.signal,
      mutation => command({ command: mutation }));
  }
  function paintSlideSelection(surface: Element | null, ids: readonly string[], cell?: string, cellEnd?: string): void {
    const selected: HTMLElement[] = [];
    for (const shape of surface?.querySelectorAll<HTMLElement>('[data-slide-shape]') ?? []) {
      const active = ids.includes(shape.dataset.slideShape ?? '');
      shape.classList.toggle('office-active-object', active);
      slideChartControls.get(shape)?.sync();
      presentationMedia.activation(shape)?.(active && ids.length === 1);
      if (active) selected.push(shape);
    }
    for (const candidate of surface?.querySelectorAll<HTMLElement>('[data-slide-cell][aria-selected]') ?? []) {
      if (candidate.dataset.slideCell !== cell) candidate.removeAttribute('aria-selected');
      candidate.removeAttribute('data-slide-cell-range');
    }
    const activeCell = cell ? surface?.querySelector('[data-slide-cell="' + CSS.escape(cell) + '"]') : undefined;
    const range = cellEnd ? slideTableRange(selectedSlideTable(currentSlide(), ids), cell, cellEnd) : undefined;
    const table = range && activeCell?.closest('table');
    if (table) paintSlideTableRange(table, range);
    else activeCell?.setAttribute('aria-selected', 'true');
    if (surface === documentRoot) {
      for (const page of documentRoot.querySelectorAll('.slide-surface')) slideSelectionFrames.get(page)?.([]);
    } else if (surface) slideSelectionFrames.get(surface)?.(selected, ids.at(-1));
    paintSlideDiagramSelection(surface);
  }

  function paintSlideDiagramSelection(surface: Element | null = currentSlideSurface()): void {
    const selection = cursor.diagram?.slideId === currentSlide().id ? cursor.diagram : undefined;
    for (const node of surface?.querySelectorAll<HTMLButtonElement>('[data-slide-diagram-node]') ?? []) {
      const owner = node.closest<HTMLElement>('[data-slide-shape]')?.dataset.slideShape;
      node.setAttribute('aria-pressed', String(Boolean(selection && selection.shapeId === owner && selection.nodeId === node.dataset.slideDiagramNode)));
    }
  }

  function selectSlideDiagramNode(page: Fields, shape: Fields, nodeId: string): void {
    if (page.id !== currentSlide().id || cursor.shapes.length !== 1 || cursor.shapes[0] !== shape.id) return;
    const changed = cursor.diagram?.nodeId !== nodeId;
    cursor.diagram = { slideId: text(page.id), shapeId: text(shape.id), nodeId };
    paintSlideDiagramSelection();
    if (changed) scheduleRibbon();
    slidePanels.syncDiagram(shape, nodeId);
  }

  function setSlideSelection(ids: string[], surface: Element | null, cell?: string, cellEnd?: string, chart?: ChartElement, pivot = cell): void {
    slideSearch.forget();
    slideTextEditing?.dismissTools();
    const changed = cursor.shapes.length !== ids.length || ids.some((id, index) => cursor.shapes[index] !== id);
    if (changed || cell !== cursor.cell || cellEnd !== cursor.cellEnd || chartElementKey(chart) !== chartElementKey(cursor.chart))
      cursor.selectionChoice++;
    if (changed) {
      closeSlideCrop?.();
      slidePreview.stop();
    }
    if (slideTools.table && (ids.length !== 1 || ids[0] !== slideTools.table.shapeId)) slideTools.stopTable();
    slideAnimations.selectionChanged(ids);
    slideGeometry.selectionChanged(ids);
    cursor.cell = cell;
    cursor.cellEnd = cellEnd;
    tablePivot = pivot;
    cursor.chart = chart;
    if (cursor.diagram && (cursor.diagram.slideId !== currentSlide().id || ids.length !== 1
      || ids[0] !== cursor.diagram.shapeId)) delete cursor.diagram;
    cursor.shapes = ids;
    slidePanels.revealObjects();
    pages.rememberSelection();
    delete cursor.range;
    pages.refreshRulers();
    paintSlideSelection(surface, ids, cell, cellEnd);
    syncRibbon();
  }
  function selectSlideShape(node: HTMLElement, cell: string | undefined, toggle = false): void {
    if (node.dataset.slideShape === undefined) return;
    const ids = nextSlideSelection(node.dataset.slideShape, toggle);
    setSlideSelection(ids, node.closest('.slide-surface'), ids.length === 1 && ids[0] === node.dataset.slideShape ? cell : undefined);
  }

  function focusSlideShape(surface: HTMLElement, node: HTMLElement, cell?: HTMLElement | null): void {
    const primary = cursor.shapes.at(-1);
    const target = cursor.shapes.includes(node.dataset.slideShape ?? '') ? cell ?? node
      : primary ? surface.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(primary) + '"]') : undefined;
    (target ?? surface).focus({ preventScroll: true });
  }

  function leaveSlideSelection(surface: HTMLElement): void {
    const nodes = [...surface.querySelectorAll<HTMLElement>('[data-slide-shape].office-active-object')];
    const parent = nodes[0] && slideParentGroup(nodes[0]);
    const target = cursor.cell && nodes.length === 1 ? nodes[0]
      : parent && nodes.every(node => slideParentGroup(node) === parent) ? parent : undefined;
    setSlideSelection(target?.dataset.slideShape ? [target.dataset.slideShape] : [], surface);
    (target ?? surface).focus({ preventScroll: true });
  }
  function slideSurface(base: Fields, item: Fields, thumbnail: boolean | 'print' | 'companion' | 'transition' = false,
    actionInShow?: (action: Fields, node: HTMLElement, hover: boolean) => void, surface: HTMLElement = createSlideCanvas(app, base, item),
    companionNavigate?: (index: number) => void, work?: SlideAssetScope, mediaLifetime?: AbortSignal,
    showAudio?: ReturnType<typeof slideShowAudio>): HTMLElement {
    const presenting = !!actionInShow;
    const staticPreview = Boolean(thumbnail) && thumbnail !== 'companion' && !presenting;
    const documentSurface = !thumbnail && !presenting;
    const editingSignal = documentSurface ? work?.signal ?? session.signal : undefined;
    const { width, height } = slideDimensions(base, item);
    const resourceUrl = work?.url ?? pictureUrl;
    const slides = list(base.slides);
    const drawings = editingSignal && session.document?.mode === 'edit'
      ? slideDrawingLocations(list(item.elements), { width, height }) : undefined;
    const markersByShape = new Map<string, { id: string; order: number }[]>();
    if (documentSurface && session.document?.mode === 'edit' && !panes.master) {
      for (const [index, effect] of list(item.animations).entries()) {
        const target = text(effect.targetShapeId);
        const markers = markersByShape.get(target) ?? [];
        markers.push({ id: text(effect.id), order: index + 1 });
        markersByShape.set(target, markers);
      }
    }
    const inputs = slideTextEditing.page(item, surface, editingSignal, documentSurface && !panes.master);
    const placeShape = mountSlideScene(surface, { width, height }, {
      app, base, item, slides, staticPreview, documentSurface, printing: thumbnail === 'print', ...optionalField('actionInShow', actionInShow),
      navigate: page => (companionNavigate ?? view.navigate)?.(page),
      ...(documentSurface && session.document?.mode === 'edit'
        ? { submit: mutation => command({ command: mutation }) } : {}),
      ...optionalField('work', work), pictureUrl: resourceUrl, ...optionalField('editingSignal', editingSignal), ...optionalField('slideTypography', projection.typography),
      ...optionalField('lifetime', work?.signal ?? session.signal),
      ...(documentSurface ? { async measure(command, signal) {
        const revision = session.document?.revision;
        const plan = await get({ view: 'presentation-frame-text', revision, command }, signal);
        if (!signal.aborted && session.document?.revision === revision && plan.document.revision === revision) return plan.content.frame;
        return undefined;
      } } : {}),
      master: Boolean(panes.master), media: presentationMedia, ...optionalField('mediaLifetime', mediaLifetime), ...optionalField('showAudio', showAudio),
      get disposed() { return lifetime.aborted },
    }, {
      editing: !thumbnail && session.document?.mode === 'edit',
      transition: thumbnail === 'transition',
      placing: shape => shape === cursor.placement?.shape,
      cell: (target, cell, editable) => inputs.cell(target, cell, editable),
      table: (target, table) => inputs.table(target, table),
      chart({ shape, node }, theme, editingSignal) {
        const active = () => currentSlide().id === item.id && cursor.shapes.length === 1 && cursor.shapes[0] === shape.id;
        slideChartControls.set(node, mountSlideChartControls(app, node, surface, shape, theme, editingSignal, {
          active,
          allowed: event => currentSlide().id === item.id && !slideTools.active && !slideTools.table
            && slideGroupTarget(node, event.altKey) === node,
          current: () => active() ? cursor.chart : undefined,
          select: element => setSlideSelection([text(shape.id)], surface, undefined, undefined, element),
          commit: (element, position) => applyCommand({ command: { kind: 'presentation.setChartElementPosition',
            slideId: text(item.id), shapeId: text(shape.id), element, position } }),
        }));
      },
      diagram({ shape, node }, nodeId, control) {
        control.setAttribute('aria-pressed', String(cursor.diagram?.slideId === item.id && cursor.diagram?.shapeId === shape.id
          && cursor.diagram?.nodeId === nodeId));
        control.addEventListener('click', event => {
          event.stopPropagation();
          if (currentSlide().id !== item.id) view.navigate(list(base.slides).findIndex(page => page.id === item.id) + 1);
          if (currentSlide().id !== item.id) return;
          const target = slideGroupTarget(node, event.altKey);
          if (cursor.shapes.length !== 1 || cursor.shapes[0] !== shape.id) selectSlideShape(target, undefined);
          if (target !== node) focusSlideShape(surface, target);
          selectSlideDiagramNode(item, shape, nodeId);
        });
        control.addEventListener('contextmenu', event => {
          if (currentSlide().id !== item.id || slideGroupTarget(node,event.altKey) !== node) return;
          event.preventDefault();
          event.stopPropagation();
          if (cursor.shapes.length !== 1 || cursor.shapes[0] !== shape.id) selectSlideShape(node,undefined);
          selectSlideDiagramNode(item,shape,nodeId);
          if (panes.inspector !== 'diagram' || !show('properties')) toggleSlideInspector('diagram');
          slidePanels.diagramMenu(event);
        });
      },
      insert({ shape, node }, anchor, kind) {
        selectSlideShape(node, undefined);
        anchor.focus({ preventScroll: true });
        openSlideContentPicker(view, anchor, kind, command => tools.dispatch({ ...command, slideId: text(item.id), placeholderId: text(shape.id) }),obj(obj(item.theme).colors));
      },
      text(target, layout) {
        const { shape, node, wordArt } = target;
        const { textBox, selectable } = layout;
        const placement = shape === cursor.placement?.shape ? cursor.placement : undefined;
        let syncResizeHandles: (() => void) | undefined;
        if (selectable && !placement) {
          node.tabIndex = 0;
          if (editingSignal && shape.type==='image' && !panes.master && !obj(shape.locks).noCrop) {
            node.addEventListener('dblclick',event=>{
              if (event.target instanceof Element && event.target.closest('button,a,input,textarea,[data-slide-cropping]')) return;
              if (slideGroupTarget(node,event.altKey)!==node || event.shiftKey || event.metaKey || event.ctrlKey) return;
              event.preventDefault();
              event.stopPropagation();
              slideMenus.closeTools();
              selectSlideShape(node,undefined);
              startSelectedSlideCrop();
            });
          }
          if (editingSignal && shape.type === 'embedded-object' && !panes.master) {
            mountSlideEmbeddedObject({
              app, anchor:node, surface, page:item, shape, signal:editingSignal, get,
              session:() => session.document,
              isCurrent:() => currentSlide().id === item.id,
              apply:command => applyCommand({ command }),
              activate() {
                if (cursor.shapes.length !== 1 || !cursor.shapes.includes(text(shape.id))) selectSlideShape(node, undefined);
                slideMenus.closeTools();
              },
            });
          }
          node.dataset.slideShape = text(shape.id);
          node.classList.toggle('office-active-object', cursor.shapes.includes(text(shape.id)) && item.id === currentSlide().id);
          const activateMedia = presentationMedia.activation(node);
          if (activateMedia) queueMicrotask(() => {
            if (node.isConnected && node.classList.contains('office-active-object') && cursor.shapes.length === 1
              && node.closest('.slide-surface') === currentSlideSurface()) activateMedia(true);
          });
          node.addEventListener('click', event => {
            if (!(event.target instanceof Element) || event.target.closest('video, audio, textarea, button, [data-slide-inline-editor]')) return;
            event.stopPropagation();
            if (item.id !== currentSlide().id) {
              view.navigate(list(base.slides).findIndex(selected => selected.id === item.id) + 1);
            }
            if (slideTools.brush) {
              const cellId = event.target.closest<HTMLElement>('[data-slide-cell]')?.dataset.slideCell;
              selectSlideShape(node, cellId);
              app.act(() => slideTools.useBrush(item, shape, cellId));
              return;
            }
            const additive = event.shiftKey || event.metaKey || event.ctrlKey;
            const target = slideGroupTarget(node, event.altKey);
            if (target !== node) {
              selectSlideShape(target, undefined, additive);
              if (event.detail) focusSlideShape(surface, target);
              slideMenus.showTools(surface);
              return;
            }
            const cell = event.target.closest<HTMLElement>('[data-slide-cell]');
            selectSlideShape(node, cell?.dataset.slideCell, additive);
            const editText = cell ? slideCellEditors.get(cell) : slideTextEditors.get(node);
            const writable = cell ?? textBox;
            if (event.detail && !additive && !slideTools.drawing && !wordArt && editText && writable.contains(event.target)
              && !event.target.closest('[data-slide-text-protected]')) {
              const caret = window.document.caretPositionFromPoint(event.clientX, event.clientY);
              const glyph = event.target.closest('[data-slide-text-offset]');
              const offset = writable.hasAttribute('data-slide-empty-text') ? 0 : caret && glyph?.contains(caret.offsetNode)
                ? slideTextOffset(node, caret.offsetNode, caret.offset) : undefined;
              if (offset !== undefined) {
                editText({ start: offset, end: offset });
                return;
              }
            }
            if (event.detail) focusSlideShape(surface, node, !additive ? cell : undefined);
            slideMenus.showTools(surface);
          });
          const animationMarkers = markersByShape.get(text(shape.id));
          if (animationMarkers) mountSlideAnimationMarkers(app, node, animationMarkers, animationId =>
            slideAnimations.select(animationId, text(shape.id)));
          if (editingSignal && drawings) syncResizeHandles = slideGeometry.mount(target, {
            drawings, slide: item, surface, size: { width, height }, settings: obj(base.viewProperties),
            signal: editingSignal, master: !!panes.master,
          });
        }
        inputs.shape(shape, node, Boolean(wordArt), layout);
        return syncResizeHandles;
      },
    });
    if (documentSurface) syncFontWarning();
    if (!thumbnail && !presenting && session.document?.mode === 'edit') {
      if (editingSignal && drawings) {
        const placeTextBox = (bounds: SlideTextBoxBounds, recovery?: FailedSlideText, vertical=false) => {
          if (surface !== currentSlideSurface() || session.document?.mode !== 'edit' || panes.master || editingSignal.aborted) return;
          currentSlideInlineEditor()?.finish();
          const before = slideFocus.capture();
          if (!before || before.slideId !== item.id) return;
          setSlideSelection([], surface);
          const shape = { type: 'shape', id: recovery?.address.shapeId ?? 'text-placement:' + crypto.randomUUID(),
            bounds, textBox: true, fill: { kind: 'none' }, textBody: { ...(vertical?{properties:{vertical:'east-asian-vertical'}}:{}),paragraphs: [{ runs: [{ text: '' }] }] } };
          cursor.placement = { shape, slideId: before.slideId, bounds, before, pageChoice: cursor.pageChoice,
            selectionChoice: cursor.selectionChoice, ...optionalField('recovery', recovery) };
          const node = placeShape(shape);
          if (node) slideTextEditors.get(node)?.();
        };
        slideTextBoxPlacers.set(surface, placeTextBox);
        slideTools.mount(surface, item, { width, height }, editingSignal, (bounds, vertical) => placeTextBox(bounds, undefined, vertical));
        const active = () => item.id === currentSlide().id && !slideTools.active;
        mountSlideCanvasTouch(surface, editingSignal, active);
        slideHoverReset.set(surface, mountSlideCanvasHover(surface, editingSignal, active));
        slideSelectionFrames.set(surface, mountSlideSelectionFrame(app, surface, item, { width, height }, editingSignal, {
          drawings,
          active: () => active() && session.document?.mode === 'edit' && !panes.master
            && surface === currentSlideSurface() && surface.dataset.documentRevision === String(session.document.revision)
            && !pages.sorting && !slidePlayer.active?.dialog.open,
          begin: () => { slideMenus.closeTools(); slideHoverReset.get(surface)?.() },
          commit: mutation => applyCommand({ command: mutation }),
        }));
        if (item.id === currentSlide().id && cursor.shapes.length > 1) paintSlideSelection(surface, cursor.shapes);
        mountSlideCanvasSelection(surface, item, editingSignal, active,
          () => cursor.shapes, (ids, backgroundClick) => {
            if (backgroundClick && slideGeometry.leave()) return;
            setSlideSelection(ids, surface);
            slideMenus.showTools(surface);
          },
          () => leaveSlideSelection(surface),
          (event, ids, dx, dy) => slideKeyboardNudge.move(event, surface, item, { width, height }, ids, dx, dy),
          ids => app.act(() => slideOperations.objects.remove(text(item.id), ids)),
          shapeIds => command({ command: { kind: 'presentation.duplicateShapes', slideId: text(item.id), shapeIds,
            dx: 127_000, dy: 127_000 } }));
        if (active()) slideKeyboardNudge.project(surface, item, { width, height });
      }
      const view = obj(base.viewProperties);
      if (editingSignal) mountSlideGrid(surface, view, { width, height }, editingSignal);
      mountSlideGuides(app, surface, view, { width, height }, editingSignal,
        editingSignal && !panes.master ? mutation => command({ command: mutation }) : undefined,
        () => followSlideGuides ? item : undefined);
    }
    return surface;
  }

  function renderSlideNotes(): void {
    if (!notes.hidden) notesPane.show(currentSlide(), session.document?.mode === 'edit');
  }

  function editSlideNotesPage(): void {
    const slideId = currentSlide().id;
    if (!slideId) return;
    app.act(async () => {
      await notesPane.flush();
      await session.pending;
      const item = currentSlide();
      const base = cursor.presentation;
      const size = obj(base.notesSize);
      if (lifetime.aborted || item.id !== slideId || !(number(size.width) > 0 && number(size.height) > 0)) return;
      const master = list(base.notesMasters).find(part => part.partPath === obj(obj(item.notes).master).partPath) ?? list(base.notesMasters)[0];
      const revision = session.document?.revision;
      const dialog = openSlideNotesPage(app, item, master, { width: number(size.width), height: number(size.height) },
        value => slideSurface(base, value, 'print'), obj(base.viewProperties), async (notes, guides) => {
          if (lifetime.aborted || session.document?.mode !== 'edit' || session.document.revision !== revision || currentSlide().id !== slideId) {
            throw new Error(local(['文稿已变更，请重新打开备注页。', 'Presentation changed. Reopen the notes page.']));
          }
          const commands = [
            ...(notes ? [{ kind: 'presentation.setNotesText', slideId, ...notes }] : []),
            ...(guides ? [{ kind: 'presentation.setViewProperties', ...guides }] : []),
          ];
          if (commands.length) await applyCommand({ command: commands.length === 1 ? commands[0] : { kind: 'document.batch', commands } });
        });
      const close = () => dialog.close();
      lifetime.addEventListener('abort', close, { once: true });
      dialog.addEventListener('close', () => lifetime.removeEventListener('abort', close), { once: true });
    });
  }
  let proofingLanguage='';
  function checkCurrentSlideSpelling(settings=false): void {
    const page = currentSlide();
    const value = slideReadingText(page);
    const language = slideTargets(list(page.elements)).flatMap(({ shape }) => list(obj(shape.textBody).paragraphs))
      .flatMap(paragraph => list(paragraph.runs)).map(run => text(run.language)).find(Boolean)
      || (/\p{Script=Han}/u.test(value) ? app.language : 'en-US');
    const revision=session.document?.revision;
    app.act(() => slideSpelling(app,{
      pages:list(cursor.presentation.slides), current:cursor.slide, settings,
      surface:currentSlideSurface,choose:code=>{proofingLanguage=code},
      replace:async command=>{
        if (!session.document || session.document.revision!==revision) throw new Error(local(['文稿已变更，请重新检查拼写','The presentation has changed. Check spelling again.']));
        await applyCommand({command});
      },
      locate:index=>view.navigate(index+1),
    },proofingLanguage||language,lifetime));
  }

  function translateSlideSelection(): void {
    const page = currentSlide();
    const range = cursor.range;
    if (!session.document || !range || range.slideId !== page.id || range.end <= range.start) return;
    const shape = slideTargets(list(page.elements)).find(item => item.shape.id === range.shapeId)?.shape;
    const selected = text(shape?.text).slice(range.start, range.end);
    openSelectionReview(app,{text:selected,...optionalField('session', scope.session),lifetime});
  }
  function printPreview(document: View) {
    projection.requirePrintable(document);
    const presentation = cursor.presentation;
    const version = text(session.snapshot.snapshot);
    return openSlidePrintPreview(app, {
      renderPrintImage: async (slideId, signal) => {
        const { content } = await get({ view: 'presentation-print-page', snapshot: version, slideId }, signal);
        signal.throwIfAborted();
        if (content.snapshot !== version || content.slideId !== slideId || !content.base64) {
          throw new Error(local(['请重新打开打印预览', 'Reopen print preview']));
        }
        return { base64: text(content.base64), hash: text(content.layoutHash),
          limitations: isList(content.limitations) ? content.limitations.map(String) : [] };
      },
      name: document.name, presentation, renderSlide: slide => slideSurface(presentation, slide, 'print'),
      ...(document.mode === 'edit' ? { writeSettings: async (printSettings) => {
        await applyCommand({ command: { kind: 'presentation.setPrintProperties', ...printSettings } });
      } } : {}),
    });
  }

  function requestEditing(source: View, error: unknown) {
    if (!(error instanceof Error) || !('code' in error) || error.code !== pptxModifyPasswordRequiredCode) throw error;
    const revision = source.revision;
    return requestDocumentPassword(app, source.name, pptxModifyPasswordRequiredCode,
      (modifyPassword, signal) => app.api('document.mode', { ...scope, edit: true, revision, modifyPassword }, signal).then(readView), lifetime);
  }

  function commitInput(wait = true, keepRejectedText = false): Promise<void> | undefined {
    const pending = notesPane.flush();
    if (pending && !wait) app.act(() => pending);
    currentSlideInlineEditor()?.finish();
    blurOfficeInput(host, '[data-slide-inline-editor]');
    if (!wait) return pending;
    const textWrites = slideRecovery.flush(keepRejectedText);
    return Promise.all([pending, textWrites]).then(() => {});
  }

  async function dispatch(native: Fields): Promise<void> {
    if (text(native.shapeId).startsWith('text-placement:')) {
      const placement = cursor.placement;
      if (!placement || session.document?.mode !== 'edit' || placement.shape.id !== native.shapeId
        || placement.slideId !== native.slideId || placement.slideId !== currentSlide().id) return;
      const editor = currentSlideInlineEditor(placement.shape.id);
      if (!editor) return;
      const range = editor.selection();
      if (native.kind === 'presentation.formatTextRange') {
        const style = obj(native.style);
        if (range.start === range.end) editor.formatInsertion(style, range);
        else editor.formatSelection(style, range);
      } else if (native.kind === 'presentation.clearTextFormatting') editor.formatSelection(undefined, range);
      else if (native.kind === 'presentation.setParagraphProperties') editor.formatParagraphs(obj(native.properties), range);
      syncRibbon();
      return;
    }
    if (native.placeholderId !== undefined) {
      if (lifetime.aborted || session.document?.mode !== 'edit' || panes.master || currentSlide().id !== native.slideId
        || cursor.shapes.length !== 1 || cursor.shapes[0] !== native.placeholderId) {
        throw new Error(local(['内容占位符已更改，请重新选择', 'The content placeholder changed. Select it again.']));
      }
      await applyCommand({ command: native, editInsertedTable: native.kind === 'presentation.addTable' });
      return;
    }
    if (native.kind === 'presentation.addSlide') {
      const roster = slideOperations.pages.roster().signature;
      await slideOperations.pages.edit([readInsertSlide(native)], roster, { kind: 'insert' });
      return;
    }
    const cellId = ['presentation.formatTextRange', 'presentation.clearTextFormatting', 'presentation.setParagraphProperties'].includes(text(native.kind))
      ? text(native.cellId) : '';
    if (native.kind==='presentation.setShowProperties' && typeof native.presenterPreference==='boolean') {
      const {presenterPreference,...command}=native;
      await applyCommand({command});
      preferPresenter=presenterPreference;
      syncRibbon();
      return;
    }
    const token = native.kind === 'presentation.insertTextToken'
      && ['symbol', 'slideNumber', 'date'].includes(text(obj(native.token).kind));
    const characterFormat = token || ['presentation.formatTextRange', 'presentation.clearTextFormatting',
      'presentation.setTextHyperlink', 'presentation.replaceTextRange', 'presentation.setShapeTextCharacters'].includes(text(native.kind));
    const paragraphFormat = native.kind === 'presentation.setParagraphProperties';
    const objectFormat = ['presentation.addAnimation','presentation.setShapeTransform','presentation.setShapeStyle',
      'presentation.setShapeEffect','presentation.setShapePictureFill','presentation.setObject3d'].includes(text(native.kind));
    const sameCell = () => native.slideId === currentSlide().id && native.shapeId === cursor.shapes[0] && cursor.shapes.length === 1 && cursor.cell === cellId;
    if (cellId && (!sameCell() || session.document?.mode !== 'edit')) return;
    const restoreCell = cellId || (objectFormat && native.shapeId === cursor.shapes[0] ? cursor.cell : undefined);
    const editor = (cellId || characterFormat || paragraphFormat || objectFormat) && native.slideId === currentSlide().id
      ? currentSlideInlineEditor(text(native.shapeId), restoreCell) : undefined;
    const range = editor?.selection();
    const pageChoice = cursor.pageChoice;
    const selectionChoice = cursor.selectionChoice;
    const focus = window.document.activeElement;
    if (native.kind === 'presentation.formatTextRange') {
      if (editor && range) {
        if (range.start === range.end) {
          editor.formatInsertion(obj(native.style), range);
          session.commands.cancelRibbon();
          syncRibbon();
          return;
        }
        native = { ...native, range };
      }
      const requested = obj(native.range);
      if (typeof requested.start === 'number' && requested.start === requested.end) return;
    }
    if ((paragraphFormat || token) && range) native = { ...native, range };
    // A table command in a folded group can keep the inline editor focused.
    // Flush it before updating the cell so the new AST revision repaints immediately.
    const tableChange = (entry:Fields) => /^presentation\.(?:setTable|clearTableDirectStyle|distributeTable|insertTable|deleteTable|mergeTable|splitTable)/u.test(text(entry.kind));
    const editTable = (tableChange(native) || native.kind === 'document.batch' && list(native.commands).some(tableChange));
    const editAction = native.kind === 'presentation.setShapeAction' || native.kind === 'document.batch'
      && list(native.commands).some(item=>item.kind === 'presentation.setShapeAction');
    const deletingShape = native.kind === 'presentation.deleteShape' || native.kind === 'document.batch'
      && list(native.commands).some(item => item.kind === 'presentation.deleteShape');
    if (deletingShape) await settleSlideDeletion();
    else if (cellId || characterFormat || (paragraphFormat || objectFormat) && editor || (editTable || editAction) && currentSlideInlineEditor()
      || native.kind === 'presentation.setCustomProperty') {
      await commitInput();
    }
    await applyCommand({ command: native });
    if (!range || lifetime.aborted || session.document?.mode !== 'edit' || pageChoice !== cursor.pageChoice || selectionChoice !== cursor.selectionChoice
      || native.slideId !== currentSlide().id || native.shapeId !== cursor.shapes[0] || cursor.cell !== restoreCell) return;
    const shape = currentSlideSurface()?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(text(native.shapeId)) + '"]');
    const target = restoreCell ? activeSlideCell() : shape;
    const active = window.document.activeElement;
    if (target?.isConnected && (active === target || active === focus || active === window.document.body)) {
      const offset = token || native.kind === 'presentation.replaceTextRange'
        ? slideReplacementEnd(native, cursor.presentation, cursor.slide) : undefined;
      (restoreCell ? slideCellEditors : slideTextEditors).get(target)?.(offset === undefined ? range : { start: offset, end: offset });
    }
  }

  function keydown(event: KeyboardEvent) {
    if (event.key === 'F5' && !event.ctrlKey && !event.metaKey && !event.altKey && session.document
        && !panes.master && !host.querySelector('dialog[open]')
        && !(event.target instanceof Element && event.target.closest('input,textarea,select,[contenteditable="true"]'))) {
      event.preventDefault();
      event.stopPropagation();
      if (!event.repeat) slidePlayer.present(event.shiftKey ? 'current' : 'beginning');
      return;
    }
    if (event.key === 'Tab' && !event.ctrlKey && !event.metaKey && !event.altKey
      && session.document?.mode === 'edit' && !panes.master && !slideTools.active) {
      const surface = currentSlideSurface();
      if (surface) {
        // Follow the browser's focus order without intercepting Tab or changing pointer selection.
        const selectFocusedDrawing = (focus: FocusEvent) => {
          const target = focus.target;
          const shape = target instanceof HTMLElement ? target.dataset.slideShape : undefined;
          if (shape && !event.defaultPrevented && surface === currentSlideSurface()) setSlideSelection([shape], surface);
        };
        surface.addEventListener('focusin', selectFocusedDrawing, { once: true, signal: lifetime });
        window.setTimeout(() => surface.removeEventListener('focusin', selectFocusedDrawing));
      }
      return;
    }
    if (event.key === 'Escape' && slideGeometry.leave()) {
      event.preventDefault();
      event.stopPropagation();
      return;
    }
    if (event.key === 'Escape' && slideTools.escape(event.repeat)) {
      event.preventDefault();
      event.stopPropagation();
      return;
    }
    if (session.document?.mode !== 'edit' || panes.master || event.isComposing
      || !(event.ctrlKey || event.metaKey) || event.altKey
      || !(event.target instanceof Element)
      || (!documentRoot.contains(event.target) && !event.target.closest('[data-slide-object]'))
      || event.target.closest('input,textarea,select,[contenteditable=true],[data-slide-inline-editor]')) return;
    const key = event.key.toLowerCase();
    const action = key === 'c' && cursor.shapes.length ? slideClipboard.copy : key === 'x' && cursor.shapes.length ? slideClipboard.cut
      : key === 'v' ? slideClipboard.paste : undefined;
    if (!action) return;
    event.preventDefault();
    event.stopPropagation();
    if (!event.repeat) app.act(action);
  }
  function handlesShortcut(event: KeyboardEvent, key: string, inText: boolean) {
    if (event.defaultPrevented || event.altKey) return true;
    if (event.repeat && (key === 's' || !inText && (key === 'z' || key === 'y'))) {
      event.preventDefault();
      return true;
    }
    if (!event.shiftKey && !panes.master && !slideTools.active && !slideTools.table
      && event.target instanceof Element && currentSlideSurface()?.contains(event.target)) {
      const format = key === 'b' ? 'bold' : key === 'i' ? 'italic' : key === 'u' ? 'underline' : undefined;
      const shape = event.target.closest<HTMLElement>('[data-slide-shape]');
      if (format && shape && (cursor.shapes.includes(shape.dataset.slideShape ?? '') || event.target.closest('[data-slide-inline-editor]'))
        && !currentSlideInlineEditor()?.composing()) {
        if (!event.repeat) syncRibbon();
        if (panes.context?.toggleFormat(format, !event.repeat)) {
          event.preventDefault();
          event.stopPropagation();
          return true;
        }
      }
    }
    return false;
  }

  // A pressed button remains valid only for its original page and target.
  // Let pointerup dispatch its click before replacing those controls.
  function holdRibbonPress() {
    const target = slideFormattingTargetKey();
    if (target) return () => target === slideFormattingTargetKey() && Boolean(ribbon.querySelector('button:active'));
    return undefined;
  }

  function refreshRibbon() {
    slideSystem.sync();
    activity.syncSummary();
    if (slideFormattingPopup && !slideFormattingPopup.valid()) {
      slideFormattingPopup.dismiss();
      slideFormattingPopup = undefined;
    }
    if (slideChartDataPopup && !slideChartDataPopup.valid()) slideChartDataPopup.dismiss();
    if (slideChartToolPopup && !slideChartToolPopup.valid()) slideChartToolPopup.dismiss();
    if (!cursor.editable || slideFormattingInputActive()) return;
    const { tabs, preferred } = ribbonTabs();
    officeRibbon.update(tabs, false, preferred);
    presentationMedia.syncButton();
    renderInspector();
    slidePreview.syncControls();
    slideFocus.paintText();
  }

  function ribbonTabs() {
    const formattingKey = slideFormattingTargetKey();
    const current = currentSlide();
    const shapes = slideTargets(list(current.elements)).map(({ shape }) => shape).filter(shape => cursor.shapes.includes(text(shape.id)));
    const cell = cursor.cell ? activeSlideCell() : undefined;
    const placement = cursor.placement?.slideId === current.id ? cursor.placement : undefined;
    const textShape = placement?.shape ?? shapes[0];
    const slideEditor = (placement || shapes.length === 1)
      ? currentSlideInlineEditor(text(textShape?.id), cursor.cell) : undefined;
    const placedText = placement && slideEditor ? { ...placement.shape, textBody: { paragraphs: slideEditor.paragraphs() } } : undefined;
    const textRange = cursor.range?.slideId === current.id && cursor.range?.shapeId === textShape?.id
      && cursor.range?.cellId === cursor.cell ? cursor.range : undefined;
    const sameFormattingObject = () => Boolean(formattingKey && formattingKey === slideFormattingTargetKey()
      && host.isConnected && !host.closest('[hidden]'));
    let formattingRange = cursor.range;
    const validFormatting = () => sameFormattingObject() && sameSlideTextRange(formattingRange, cursor.range);
    let undoFormatPreview: (() => void) | undefined;
    const tabs = panes.master ? slideMasterRibbon(view, cursor.presentation,
        panes.master, switchSlideMaster, part => slideOutput.background(undefined, part), slidePreview.theme)
        : slidesRibbon(view, cursor.presentation, omitUndefined({ slide: current, shapes, shapeOrder: cursor.shapes, cellId: cursor.cell, cellEnd: cursor.cellEnd, sectionId: pages.section,
          chartElement: cursor.chart,
          textRange, placedText,
          textEditing: Boolean(slideEditor), editorParagraphs: slideEditor?.paragraphs(),
          insertionFormat: textRange?.start === textRange?.end ? slideEditor?.currentFormat() : undefined,
          selectedFormats: textRange && textRange.start < textRange.end ? slideEditor?.selectedFormats() : undefined,
          inheritedTextFormat: cell ? slideCellTextFormats.get(cell) : undefined }),
          route => {
            if (preferPresenter && displayPicker && !displayPicker.disabled && displayPicker.isConnected) {
              const picker=displayPicker;
              const target=captureSlideOverlay(picker);
              if (target) {
                app.act(()=>selectSlideAudience(app,picker,audience=>slidePlayer.present(route,
                  {audience,restoreFocus:target.restoreFocus}),target,picker.value));
                return;
              }
            }
            slidePlayer.present(route);
          }, kind => {
            const presentation = cursor.presentation;
            const part = kind === 'notes' ? list(presentation.notesMasters)[0]
              : kind === 'handout' ? list(presentation.handoutMasters)[0] : obj(current.master);
            masterReturnTab = officeRibbon.activeTab() === 'design' ? 'design' : 'view';
            switchSlideMaster(text(part?.partPath));
          }, toggleSlideInspector,
          { copy: slideClipboard.copy, cut: slideClipboard.cut, paste: slideClipboard.paste, pasteOptions: slideClipboard.pasteOptions,
            text: Boolean(currentSlideInlineEditor() || cursor.cell), pages: Boolean(slideAreas.clipboardSlideThumbnail()),
            canCutPages: cursor.thumbnails.ids.size < list(cursor.presentation.slides).length, canPaste: !panes.master },
          { draw: slideTools.draw, ...optionalField('drawing', slideTools.drawing), currentSlide,
            gridOptions: {
              grid: show('grid'), follow: followSlideGuides,
              update(grid, follow) {
                followSlideGuides = follow;
                if (show('grid') !== grid) toggle('grid');
                else syncRibbon();
              },
            },
            zoomTools: pages.views.zoomTools, transitionTab: () => officeRibbon.activate('transition'),
            currentView: pages.views.currentView,
            comments: {
              selection: slideCommentSelection, visible: showSlideComments, details: showSlideCommentDetails,
              toggleDetails: () => {showSlideCommentDetails=!showSlideCommentDetails;syncRibbon()},
              toggle: () => { showSlideComments = !showSlideComments; syncRibbon() },
              locate: (key, page, target) => {
                if (properties.hidden || panes.inspector !== 'comments') toggleSlideInspector('comments');
                locateSlideComment(key, page, target, true);
                officeRibbon.activate('review');
              },
              create: anchor => {
                const slideId = text(current.id);
                const before = new Set(slideComments(current, cursor.slide + 1).map(item => item.key));
                composeSlideComment(app, anchor, slideId, { ...optionalField('shapeId', shapes.length === 1 ? text(shapes[0]?.id) : undefined) },
                  async command => {
                    await applyCommand({ command });
                    if (currentSlide().id !== slideId) return;
                    const added = slideComments(currentSlide(), cursor.slide + 1).find(item => !before.has(item.key));
                    if (added) {
                      slideCommentSelection.active = added.key;
                      slideCommentSelection.author = '';
                      syncRibbon();
                    }
                  });
              },
            },
            ...optionalField('tablePivot', tablePivot ?? cursor.cell),
            selectCells: (first, last) => setSlideSelection(cursor.shapes, currentSlideSurface(), first, last, undefined, tablePivot ?? cursor.cell),
            selectDiagramObjects: mode => {
              if (panes.inspector === 'diagram' && show('properties')) toggleSlideInspector('diagram');
              slideTools.reset();
              delete cursor.diagram;
              const surface = currentSlideSurface();
              const ids = mode === 'pointer' ? cursor.shapes : list(currentSlide().elements)
                .filter(item => !item.inheritedFrom && !item.hidden && !obj(item.locks).noSelect
                  && (mode === 'all' || item.type === 'audio')).map(item => text(item.id));
              setSlideSelection(ids,surface);
              if (mode === 'pointer') surface?.querySelector<HTMLElement>('.office-active-object')?.focus({preventScroll:true});
            },
            ...optionalField('diagramNodeId', cursor.diagram?.slideId === current.id && cursor.diagram?.shapeId === shapes[0]?.id
              ? cursor.diagram?.nodeId : undefined),
            chartScene: () => {
              const node = currentSlideSurface()?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(text(shapes[0]?.id)) + '"]');
              return node ? slideChartControls.get(node)?.entries() ?? [] : [];
            },
            selectChartElement: target => setSlideSelection([text(shapes[0]?.id)], currentSlideSurface(), undefined, undefined, target),
            trimMedia: (anchor, shape, save) => {
              const frame = presentationMedia.selectedFrame();
              openSlideMediaTrim(tools, anchor, shape, signal => presentationMedia.preview(shape, signal),
                frame?.querySelector<HTMLMediaElement>('video,audio') ?? undefined, save);
            },
            linkVideo: file => presentationMedia.resources.link(file),
            playMedia: () => presentationMedia.selectedFrame()?.querySelector<HTMLButtonElement>('.office-slide-media-controls button, .office-slide-play')?.click(),
            stopAnimation: slideAnimations.stop, focusCanvas: () => currentSlideSurface()?.focus({ preventScroll: true }),
            drawMotion: slideAnimations.drawMotion,
            ...optionalField('activeAnimation', slideAnimations.active), previewAnimation: slideAnimations.previewSelected,
            ...optionalField('tableTool', slideTools.table?.tool.kind), startTableTool: slideTools.startTable,
            ...optionalField('tablePen', tablePen), updateTablePen: line => {
              tablePen = line;
              if (slideTools.table?.tool.kind === 'border') {
                slideTools.stopTable();
                slideTools.startTable({ kind: 'border', line });
              } else syncRibbon();
            },
            formatting: {
              valid: validFormatting, settled: scheduleRibbon,
              track: dismiss => { slideFormattingPopup = { dismiss, valid: validFormatting } },
              begin: field => {
                if (!sameFormattingObject()) return;
                formattingRange = cursor.range;
                if (field) slideFormattingInput = { field, valid: validFormatting };
                slideFocus.paintText();
              },
              focus: () => {
                if (!validFormatting()) return;
                const editor = currentSlideInlineEditor(text(textShape?.id), cursor.cell);
                const surface = currentSlideSurface();
                const primary = cursor.shapes.at(-1);
                const selected = primary ? surface?.querySelector<HTMLElement>(
                  '[data-slide-shape="' + CSS.escape(primary) + '"]') : undefined;
                (editor?.root ?? activeSlideCell() ?? selected ?? surface)?.focus({ preventScroll: true });
                slideFocus.paintText();
              },
              preview: style => {
                undoFormatPreview?.();
                undoFormatPreview = undefined;
                if (!style || !validFormatting()) return;
                const editor = currentSlideInlineEditor(text(textShape?.id), cursor.cell);
                const range = formattingRange;
                if (editor) {
                  if (!range || range.end <= range.start) return;
                  editor.previewSelection(style, range);
                  undoFormatPreview = () => { editor.previewSelection(undefined, range); slideFocus.paintText() };
                } else {
                  const targets = cursor.cell ? [activeSlideCell()]
                    : shapes.map(shape => currentSlideSurface()?.querySelector<HTMLElement>(
                      '[data-slide-shape="' + CSS.escape(text(shape.id)) + '"]'));
                  const previews = targets.flatMap(node => {
                    const preview = node && slideTextPreviews.get(node);
                    return preview ? [preview] : [];
                  });
                  for (const preview of previews) preview.render(formatSlideTextSelection(preview.paragraphs, style, range));
                  undoFormatPreview = () => {
                    for (const preview of previews) preview.render(preview.paragraphs);
                    slideFocus.paintText();
                  };
                }
                slideFocus.paintText();
              },
            },
            context: controls => { panes.context = controls },
            crop: startSelectedSlideCrop,
            formatObject: () => {
              slideMenus.closeTools();
              if (panes.inspector !== 'properties' || !show('properties')) toggleSlideInspector('properties');
            },
            editText: () => {
              const node = currentSlideSurface()?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(cursor.shapes[0] ?? '') + '"]');
              if (node) slideTextEditors.get(node)?.();
            },
            brush: (kind, continuous, style, textOnly) => app.act(() => slideTools.startBrush(kind, continuous, style, textOnly)),
            ...optionalField('activeBrush', slideTools.brush), ...optionalField('continuousBrush', slideTools.continuousBrush),
            editPath: () => {
              const id = text(shapes[0]?.id);
              slideGeometry.toggle(id);
              syncRibbon();
            },
            ...optionalField('fitAfterEdit', shapes.length === 1 && !panes.master && slideTextEditing ? {
              selected: slideTextEditing.reviewing(current.id, shapes[0]?.id),
              toggle: () => {
                slideTextEditing?.toggleFit(text(current.id), text(shapes[0]?.id));
                syncRibbon();
              },
            } : undefined),
            inkSettings: slideTools.inkSettings,
            editingPath: slideGeometry.matches(current.id, shapes[0]?.id) ?? false,
            mergeShapes: slidePreview.merge,
            previewTransition: slidePreview.transition, stopTransition: () => slidePreview.stop('transition'),
            selectedPages: () => [...cursor.thumbnails.ids],
            previewBackground: slidePreview.background,
            previewEffect: candidate => {
              const surface = currentSlideSurface(), item = currentSlide(), id = text(candidate.id);
              if (!surface || !id || cursor.shapes.length!==1 || id!==cursor.shapes[0]) return;
              const origin = surface.querySelector<HTMLElement>('[data-slide-shape="'+CSS.escape(id)+'"]');
              if (!origin?.parentElement) return;
              const replace = (members:Fields[]):Fields[] => members.map(member=>member.id===id?candidate:
                member.children?{...member,children:replace(list(member.children))}:member);
              const owners = list(item.elements).filter(owner=>owner.id===id || owner.children &&
                slideTargets(list(owner.children)).some(({shape})=>shape.id===id));
              if (!owners.length) return;
              const page = slideSurface(cursor.presentation,{...item,elements:replace(owners)},'transition');
              const overlay = page.querySelector<HTMLElement>('[data-slide-text-object="slide:'+CSS.escape(id)+'"]');
              if (!overlay) return;
              overlay.removeAttribute('data-slide-text-object');
              overlay.dataset.slideEffectPreview=id;
              overlay.inert=true;
              overlay.setAttribute('aria-hidden','true');
              const opacity=origin.style.opacity;
              origin.style.opacity='0';
              origin.after(overlay);
              return ()=>{overlay.remove();origin.style.opacity=opacity};
            },
            previewObjectColor: slidePreview.objectColor,
            pickSlideColor: async () => {
              const surface = currentSlideSurface(), revision = session.document?.revision, ids = [...cursor.shapes];
              if (!surface || !session.signal || !session.document) return;
              const page = currentSlide();
              const paint = await pickSlidePixel(app, surface, () => slideOutput.raster(cursor.presentation,page), session.signal);
              if (currentSlideSurface() === surface && currentSlide().id === page.id && session.document?.revision === revision
                && ids.length === cursor.shapes.length && ids.every((id,index) => id===cursor.shapes[index])) return paint;
              return undefined;
            },
            inheritanceVisible: documentRoot.hasAttribute('data-slide-inheritance-open'),
            toggleInheritance: () => {
              documentRoot.toggleAttribute('data-slide-inheritance-open');
              syncRibbon();
            },
            openCompanion: pages.showSlideCompanion, openSorter: pages.showSlideSorter, importFromFile: importSlidesFromFile,
            foldSections: pages.foldSections,
            inspectTiming: () => openSlideTimingInspection(app, scope, text(current.id), lifetime),
            preferPresenter,displayPicker: displayPicker ??= slideDisplayPicker(app, lifetime),
            countdown: () => openSlideCountdown(app, lifetime, () => {
              if (session.document && !ribbon.hidden) slidePlayer.present('current');
            }),
            previewTheme: slidePreview.theme, chooseDesign: anchor => openSlideSource(anchor, 'design'),
            readMode: pages.readMode, arrangeViews: pages.arrangeViews,
            presentOnDisplay: anchor => {
              const target = captureSlideOverlay(anchor);
              if (target) app.act(() => selectSlideAudience(app, anchor, audience => slidePlayer.present('beginning',
                { audience, restoreFocus: target.restoreFocus }), target, displayPicker?.value));
            },
            chartData: editSlideChartData,
            chartTool: showSlideChartTool,
            overlayFocus: anchor => {
              const target = captureSlideOverlay(anchor);
              return target && (() => requestAnimationFrame(() => target.restoreFocus(true, true)));
            },
            propertiesOpen: show('properties') && panes.inspector === 'properties',
            record: mode => openSlideRecording(app, mode, lifetime, () => {
              slidePlayer.present('current', { recording: true });
              return slidePlayer.active;
            }, downloadFile),
            protectPresentationCopy: files.protectCopy, comparePresentation: anchor => openSlideSource(anchor, 'comparison'),
            rehearse: onlyThisPage => slidePlayer.present(onlyThisPage ? [text(currentSlide().id)] : 'beginning', { rehearsal: true }),
            keepInk: slidePlayer.keepInk, toggleKeepInk: () => { slidePlayer.keepInk = !slidePlayer.keepInk; syncRibbon() },
            ...slidePictures,
            exportObject: slideOutput.object, exportBackground: slideOutput.background,
            exportModel: model => downloadDocumentResource(text(model.resourceId),
              safeFilename(text(model.partPath).split('/').at(-1) ?? '', 'model.glb')),
            copyReadingOrder: pages.views.copyReadingOrder, spellPage: checkCurrentSlideSpelling, translateSelection: translateSlideSelection,
            editNotesPage: editSlideNotesPage, exportSlide: slideOutput.page, exportPageImages: slideOutput.images, publishPresentation: slideOutput.publish, exportNotes: slideOutput.notes,
            replaceText: slideSearch.replace,
            findNext: anchor => {
              const query = find.value.trim();
              if (query) app.act(() => slideSearch.next(query));
              else slideSearch.prompt(anchor, find);
            },
            exportVideo: slideOutput.video,
            compressPictures: (slideId, ids, bySize) => {
              const revision = session.document?.revision;
              const signal = session.signal;
              if (!signal || session.document?.mode !== 'edit') return;
              openSlidePictureCompression(app, list(cursor.presentation.slides), slideId, ids, signal,
                resource => app.api('document.resource', { ...scope, resource, revision }, signal).then(readDocumentAsset), async commands => {
                  const state = readView(await app.api('document.status', scope, signal));
                  if (revision !== state.revision || revision !== session.document?.revision || state.mode !== 'edit') {
                    throw new Error(local(['文稿已变化，请重新打开压缩窗口', 'Document changed. Reopen the compression dialog.']));
                  }
                  await applyCommand({ command: { kind: 'document.batch', commands } });
                }, async files => {
                  const state = readView(await app.api('document.status', scope, signal));
                  signal.throwIfAborted();
                  if (session.document?.revision !== revision || state.revision !== revision) {
                    throw new Error(local(['文稿已变化，请重新打开压缩窗口', 'Document changed. Reopen the compression dialog.']));
                  }
                  const only = Object.entries(files);
                  if (only.length === 1) {
                    const [name, contents] = itemAt(only, 0);
                    downloadFile(new Blob([new Uint8Array(contents)], {
                      type: /\.png$/iu.test(name) ? 'image/png' : 'image/jpeg',
                    }), name);
                  } else downloadFile(new Blob([new Uint8Array(officeArchive(files))], {
                    type: 'application/zip',
                  }), 'compressed-pictures.zip');
                }, bySize);
            },
          });
    let preferred: string | undefined;
    const pictures = shapes.length > 1 && shapes.every(shape => shape.type === 'image');
    const item = (shapes.length === 1 || pictures) && !panes.master ? shapes[0] : undefined;
    const selection = item ? JSON.stringify([current.id, item.type, ...shapes.map(shape => shape.id)]) : '';
    if (ribbonInMaster !== Boolean(panes.master)) {
      preferred = panes.master ? 'slide-master' : masterReturnTab;
    } else if (item && ribbonSelection !== selection) {
      if (item.type === 'image') preferred = 'picture';
      if (item.type === 'chart') preferred = 'chart';
      if (item.type === 'video' || item.type === 'audio') preferred = 'media';
    }
    ribbonSelection = selection;
    ribbonInMaster = Boolean(panes.master);
    return { tabs, preferred };
  }

  const notes = element('div', 'office-notes');
  notes.id = 'pptx-notes-' + crypto.randomUUID();
  notes.setAttribute('role', 'region');
  notes.setAttribute('aria-label', officeLabel(app, ['讲者备注', 'Speaker notes']));
  notes.hidden = true;
  session.panes.center.append(notes);
  const slideAreas = mountSlideFocus({
    panel: host, navigation, navContent, documentRoot, notes, properties, inspector, ribbon, reading,
    signal: lifetime, currentSlideSurface, focusCurrentSlide, scheduleRibbon,
    panes,
  });

  const cursor: SlideEditorCursor = {
    slide: Math.max(0, Number(localStorage.getItem(savedSlide)) || 0), shapes: [], pageChoice: 0, selectionChoice: 0,
    cell: undefined, cellEnd: undefined, chart: undefined,
    app, ribbon, shortcutPrefix, documentRoot, lifetime, currentSlide, currentSlideSurface, currentSlideInlineEditor, activeSlideCell,
    cellEditors: slideCellEditors, inlineEditors: slideInlineEditors, thumbnails: { ids: new Set<string>() },
    capture: captureSlideOverlay, thumbnail: slideAreas.clipboardSlideThumbnail,
    inheritedFormat: node => slideTextPreviews.get(node)?.inheritedFormat,
    read: get, reload: load, commitInput, openPage: view.navigate, selectShape: selectSlideShape,
    async flush(allowRetainedDraft = false) {
      slideKeyboardNudge.finish();
      await commitInput(true, allowRetainedDraft);
      await activity.saving;
      await session.pending;
      if (!allowRetainedDraft) activity.requireResolvedDrafts();
    },
    found: session.commands.found,
    edit: (command, slideNavigation) => applyCommand({ command, ...optionalField('slideNavigation', slideNavigation) }),
    get document() { return session.document },
    get signal() { return session.signal },
    get presentation() { return obj(session.snapshot.presentation) },
    get snapshotRevision() { const { revision } = session.snapshot; return typeof revision === 'number' ? revision : undefined },
    get page() { return cursor.slide + 1 },
    get slideId() { return text(currentSlide().id) },
    get editable() { return !lifetime.aborted && session.document?.mode === 'edit' },
    get pendingMutation() { return session.pending },
  };
  const slideSearch = createSlideSearch(cursor);
  const presentationMedia = createPresentationMedia({
    app, documentRoot, ribbon, currentSlideSurface,
    selection: () => cursor.shapes,
    navigate: view.navigate,
    pictureUrl,
    chooseVideo: (label, anchor, run) => chooseFile(label, anchor, ['mp4', 'webm'], run),
    version: () => session.document,
    read: (resource, revision, signal) => app.api('document.resource', { ...scope, resource, revision }, signal).then(readDocumentAsset),
  });
  const slidePlayer = createSlidePlayer(session, cursor, {
    local,
    prepare() {
      slidePreview.stop();
      if (slideTools.table) {
        slideTools.stopTable();
        scheduleRibbon();
      }
    },
    render(base, page, source, revision, playback) {
      const signal = playback?.signal ?? source.signal;
      const work = presentationMedia.resources.assets(signal, revision, undefined, source.read, true, { source, ...optionalField('visible', playback?.visible) });
      const surface = slideSurface(base, page, true, playback?.action, createSlideCanvas(app, base, page),
        undefined, work, playback?.signal, playback?.audio);
      return { surface, ready: work.ready };
    },
    commit: commands => applyCommand({ command: { kind: 'document.batch', commands } }),
    media: presentationMedia.resources.media, focusTarget: slideRibbonControl, download: downloadFile,
  });
  const slideFocus = createSlideSelection(cursor, {
    focusedSlideThumbnail: slideAreas.focusedSlideThumbnail, setSlideSelection, scheduleRibbon,
    syncThumbnails: focus => pages.syncThumbnails(focus),
  });

  const slideRecovery = createSlideTextRecovery(cursor, {
    id, jumpToNativeSlide: slideFocus.jump, textEditors: slideTextEditors, textBoxPlacers: slideTextBoxPlacers,
    changed() { if (!lifetime.aborted) activity.syncDraft() },
  });
  const notesPane = mountSlideNotesPane(app, notes, (slideId, paragraphTexts, expectedParagraphTexts) => applyCommand({
    command: { kind: 'presentation.setNotesText', slideId, paragraphTexts, expectedParagraphTexts },
  }), lifetime);
  const slideKeyboardNudge = mountSlideKeyboardNudge(lifetime, mutation => {
    app.act(() => applyCommand({ command: mutation }));
  });
  const activity = createSlideActivity(session, cursor, panes, {
    notes: notesPane, recovery: slideRecovery, nudge: slideKeyboardNudge,
  });
  notes.addEventListener('input', activity.syncDraft, { signal: lifetime });
  const slideOutput = createSlideOutput(session, cursor, {
    image: activity.image, resources: presentationMedia.resources,
    render: (deck, page, work) => slideSurface(deck, page, 'print', undefined, createSlideCanvas(app, deck, page), undefined, work),
  });
  const slidePictures = createSlidePictureEditing(cursor, session, slideOutput.raster);
  const slidePreview = createSlideEditorPreview(cursor, {
    panes, inspector, media: presentationMedia,
    selectAnimation: (id, target, control) => slideAnimations.select(id, target, control),
    get animation() { return slideAnimations.active },
    prepare(surface) {
      slideMenus.closeTools();
      closeSlideCrop?.();
      slideHoverReset.get(surface)?.();
    },
    renderPrevious: (base, previous) => slideSurface(base, previous, 'transition'),
    renderSample: (base, item, work) => slideSurface(base, item, true, undefined, createSlideCanvas(app, base, item), undefined, work),
  });
  const slideAnimations = createSlideAnimationEditing(cursor, {
    inspector, propertiesTitle, preview: slidePreview, syncRibbon,
    get open() { return panes.inspector === 'animation' && !properties.hidden },
    reveal() { toggleSlideInspector('animation') },
    selectShape: targetId => setSlideSelection([targetId], currentSlideSurface()),
  });
  const slidePanels = createSlideInspector(cursor, {
    panes, properties, propertiesTitle, inspector, comments: slideCommentSelection, locateComment: locateSlideComment,
    select: (id, additive) => setSlideSelection(nextSlideSelection(id, additive), currentSlideSurface()),
    selectDiagram: selectSlideDiagramNode,
    showObjects: () => toggleSlideInspector('objects'),
    refresh: renderInspector, refreshRibbon: syncRibbon, syncMarkers: syncSlideCommentMarkers,
    animation: slideAnimations,
  });
  const slideTools = createSlideDrawingTools(cursor, {
    host, syncRibbon, dispatch: command, commitInput,
    dismiss(surface) {
      slideTextEditing.dismissTools();
      if (surface) slideHoverReset.get(surface)?.();
    },
  });
  const slideGeometry = createSlideGeometryEditing(cursor, {
    select: setSlideSelection,
    movementBlocked: () => Boolean(slideTools.active || pages.sorting || slidePlayer.active?.dialog.open),
    geometryChanged: () => { if (!ruler.hidden) pages.refreshRulers() },
    syncRibbon,
    submit: mutation => command({ command: mutation }),
    dispatch: command => tools.dispatch(command),
    async measure(command, signal) {
      const revision = session.document?.revision;
      const plan = await get({ view: 'presentation-frame-resize', revision, command }, signal);
      if (!signal.aborted && session.document?.revision === revision && plan.document.revision === revision) return plan.content.frame;
      return undefined;
    },
  });
  const slideOperations = createSlideOperations(cursor, {
    id, panes, commitInput, raster: slideOutput.raster, settleDeletion: settleSlideDeletion,
  });
  const slideClipboard = createSlideClipboardSelection(cursor, slideOperations);
  const slideMenus = createSlideCanvasMenus(cursor, {
    host, panes, textActions: slideClipboard.textActions, referenceAction, syncRibbon,
    get hideTools() { return slideTools.active },
    select: setSlideSelection, selectionKey: slideFormattingTargetKey,
    exportMedia: resource => presentationMedia.resources.exportMedia(resource),
    track: popup => { slideFormattingPopup = popup },
  });
  const slideTextEditing = createSlideTextEditing(cursor, {
    clipboard: slideClipboard, focus: slideFocus, recovery: slideRecovery,
    textEditors: slideTextEditors, previews: slideTextPreviews, cellFormats: slideCellTextFormats,
    tools: slideTools, menus: slideMenus, commands: session.commands, formattingInputActive: slideFormattingInputActive,
    get formatting() { return Boolean(slideFormattingPopup || slideFormattingInput) },
    select: setSlideSelection, resume: resumeSlideProjection, apply: applyCommand,
  });
  const files = createSlideFileMenu(session, cursor, slideOutput, revealShape);
  attachSlideRibbon(session.commands, files.publishPdf);
  const slideSystem = presentationSystemMenu(app,host,{
    active:()=>!!session.document && app.activeEditorFile()?.resource===id,
    state:()=>({
      editable:session.document?.mode==='edit',writing:!finalPresentation(cursor.presentation)&&!panes.master,
      slide:!!currentSlide().id,canUndo:!!session.document?.canUndo,canRedo:!!session.document?.canRedo,
      ink:!!inkTargets(false).length,deckInk:!!inkTargets(true).length,
    }),
    files:fileCommands,windows:()=>app.presentationWindows(),close:()=>app.closePresentationTab(tab),
    commandGroups:officeRibbon.commandGroups,trigger:officeRibbon.runCommand,search:officeRibbon.search,
    textBox: slideTools.textBox,
    deleteInk:all=>app.act(async()=>{
      const commands=inkTargets(all);
      if(commands.length)await applyCommand({command:commands.length===1?commands[0]:{kind:'document.batch',commands}});
    }),mode,undo,redo,
  });

  const pages = createSlideWorkspace(session, cursor, {
    savedSlide, panes, notes, focusCurrentSlide, syncSummary: activity.syncSummary, slideSearch, slideFocus, operations: slideOperations.pages, presentSlides: slidePlayer.present,
    comments: () => toggleSlideInspector('comments'),
    importSlidesFromFile, renderSlidePage, switchSlideMaster, renderSlideNotes, deactivate,
    thumbnail: (base, item) => slideSurface(base, item, true),
    formatBackground: anchor => panes.context?.formatBackground(anchor),
    saveBackground: slideOutput.background,
    hasDraft: () => Boolean(currentSlideInlineEditor()?.hasDraft() || notesPane.hasDraft),
    focusedSlideThumbnail: slideAreas.focusedSlideThumbnail,
    leavePage(previous, pageId, editable) {
      deactivateSlideInteractions(previous);
      if (!editable || !previous) return;
      slideFocus.remember(pageId, cursor.placement?.slideId === pageId ? cursor.placement.before : undefined);
      slideHoverReset.get(previous)?.();
      const editor = previous.querySelector<HTMLElement>('[data-slide-inline-editor]');
      if (editor) slideInlineEditors.get(editor)?.finish();
    },
    pageChanged(id, changed) {
      if (changed) {
        slideMasterFocusReturn = undefined;
        slideGeometry.clear();
        slideAnimations.clear();
      }
      slideRecovery.pageChanged(id);
    },
    paintSelection(previous, surface) {
      paintSlideSelection(documentRoot, []);
      if (cursor.shapes.length) paintSlideSelection(surface ?? null, cursor.shapes, cursor.cell, cursor.cellEnd);
      if (previous?.contains(window.document.activeElement)) documentRoot.focus({ preventScroll: true });
      renderSlideNotes();
      if (slideTools.drawing) slideTools.reset();
      else scheduleRibbon();
    },
  });

  const editHistory = createSlideEditHistory(session, cursor, {
    slideFocus, panes, slideCellEditors, setSlideSelection, switchSlideMaster,
    recovery: slideRecovery, stopPreview: slidePreview.stop,
  });

  const projection = createSlideProjection(session, cursor, {
    pages, edits: editHistory, notes: notesPane, player: slidePlayer, media: presentationMedia,
  });

  function deactivate() {
    deactivateSlideInteractions(currentSlideSurface());
    if (slideTools.active) slideTools.reset();
  }
  function compatibilityTarget() {
    if (panes.master || cursor.shapes.length !== 1) return;
    const page = currentSlide();
    const matches = slideTargets(list(page.elements)).filter(({shape}) => shape.id === cursor.shapes[0]);
    if (page.id && matches.length === 1) return text(obj(itemAt(matches, 0).shape.meta).nodeId) || 'pptx:shape:' + page.id + ':' + cursor.shapes[0];
    return undefined;
  }
  function revealShape(page: number, revision: number, shapeId?: string) {
    view.navigate(page);
    if (!shapeId || shapeId === 'page' || shapeId === 'notes') return;
    requestAnimationFrame(() => {
      if (lifetime.aborted || session.document?.revision !== revision || cursor.slide + 1 !== page ||
          !slideTargets(list(currentSlide().elements)).some(({ shape }) => shape.id === shapeId)) return;
      setSlideSelection([shapeId], currentSlideSurface());
      syncRibbon();
    });
  }

  return {
    status: pages.views.status, files, search: slideSearch, references: createSlideReferences(slideFocus),
    history: slideFocus.history, menus: slideMenus,
    panels: slidePanels, activity, flush: cursor.flush,
    inlineEditor: currentSlideInlineEditor, mount: pages.mount, projection,
    stopEditing() {
      currentSlideInlineEditor()?.retainDraft();
      deactivate();
    },
    // Switching tabs already commits the live controls during disposal.
    // A workspace change must settle all drafts, closing may retain them.
    async flushEdits(reason?: 'close' | 'workspace' | 'tab') {
      if (reason && reason !== 'tab') await cursor.flush(reason === 'close');
    },
    resetPages: pages.resetPages, beginModeChange: pages.beginModeChange, captureMode: pages.captureMode,
    compatibilityTarget, dispatch, keydown, handlesShortcut, requestEditing, commitInput,
    beginEdit: editHistory.beginEdit, saveRevision: editHistory.saveRevision, observeRevision: editHistory.observeRevision,
    captureOverlay: captureSlideOverlay,
    refreshRibbon, holdRibbonPress, layout: pages.layout, shown: pages.shown, closePane: pages.closePane,
    printPreview, resetControls: pages.resetControls,
    syncMode(editable: boolean) {
      slideSystem.sync();
      pages.views.mode(editable, session.snapshot);
    },
    leave: pages.leave,
    dispose() {
      slideGeometry.clear();
      slideSystem.dispose();
      slidePlayer.active?.close();
      presentationMedia.resources.dispose();
    },
    hideOverlays() {
      slideFormattingPopup?.dismiss();
      slideChartDataPopup?.dismiss();
      slideChartToolPopup?.dismiss();
    },
    preserveViewport: pages.preserveViewport,
    clearMode: pages.clearMode,
  };
}
