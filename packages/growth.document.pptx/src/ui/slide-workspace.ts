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
import type { OfficeDisplay } from '@mokrew/document/ui/office-workbench';
import type { SlideEditorDocument as View, SlideEditorCursor, SlideEditorHost, SlidePanelState } from './slide-editor-host.js';
import { element } from '@mokrew/workbench/ui/elements';
import { omitUndefined, optionalField, itemAt, isList, object as obj, numeric as number, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { mountSlidePages, type SlideViewport } from './slide-pages.js';
import type { createSlideSelection, SlideNativeSelection } from './slide-selection.js';
import type { createSlideOperations } from './slide-operations.js';
import type { SlideRoute } from './slide-player.js';
import type { createSlideSearch } from './slide-search.js';
import { rememberPresentation } from './pptx-file-actions.js';
import { createSlideViewControls } from './slide-view-controls.js';
import { mountSlideRulers } from './slide-ruler.js';
import { mountSlideMasterView } from './slide-master-view.js';
import { mountSlideNavigation, slideTitle, type SlideNavigation } from './slide-navigation.js';
import { openSlideCompanion, openSlideSorter, type SlideWindowArrangement } from './slide-workbench-views.js';
import { createSlideCanvas } from './slide-scene.js';

type PageEditor = {
  savedSlide: string;
  notes: HTMLElement;
  syncSummary(): void;
  panes: SlidePanelState;
  focusCurrentSlide(surface: HTMLElement | null): void;
  operations: ReturnType<typeof createSlideOperations>['pages'];
  slideSearch: ReturnType<typeof createSlideSearch>;
  slideFocus: ReturnType<typeof createSlideSelection>;
  comments(): void;
  presentSlides(route: SlideRoute): void;
  switchSlideMaster(partPath?: string): void;
  thumbnail(base: Fields, item: Fields): HTMLElement;
  renderSlidePage(base: Fields, item: Fields, thumbnail: boolean | 'companion', paper: HTMLElement,
    signal: AbortSignal, revision: number, astRevision?: number, navigate?: (index: number) => void): Promise<void>;
  renderSlideNotes(): void;
  importSlidesFromFile(anchor: HTMLElement): void;
  formatBackground(anchor: HTMLElement): void;
  saveBackground(id: string): Promise<void>;
  leavePage(surface: HTMLElement | undefined, id: string, editable: boolean): void;
  pageChanged(id: string | undefined, changed: boolean): void;
  paintSelection(previous?: HTMLElement, surface?: HTMLElement): void;
  focusedSlideThumbnail(): string | undefined;
  hasDraft(): boolean;
  deactivate(): void;
};

function deckDimensions(size: Fields) {
  return { width: number(size.width) || 12_192_000, height: number(size.height) || 6_858_000 };
}

// Keep a single projection of the deck for the editor, reader and thumbnails.
// A file-only save may retain it, but an AST revision or a draft invalidates it.
export function createSlideWorkspace(session: SlideEditorHost, cursor: SlideEditorCursor, editor: PageEditor) {
  const { app, tab, lifetime, view, syncDisplay } = session;
  const { host, documentRoot, navigation, workspace, center, ruler, navContent, navigationTitle,
    rulerTrack, properties, propertiesTitle } = session.panes;
  const { pageTools, tools, file: chooseFile } = view;
  const { syncRibbon, scheduleRibbon, mode, printDocument, saveCurrentAs } = session.commands;
  const { currentSlide, thumbnails } = cursor;
  const { savedSlide, panes, slideSearch, slideFocus, operations, thumbnail,
    importSlidesFromFile, renderSlidePage, switchSlideMaster, renderSlideNotes, presentSlides } = editor;
  // A new native session gets a new resource ID. Carry only the current
  // slide across a close/reopen, keeping draft and selection state local.
  const slideBookmark = (path: string) => app.storage(':pptx-bookmark:' + path);
  let slideViewport: { mode: View['mode']; remember: () => void; preserve: () => (() => void) | undefined;
    measure: () => SlideViewport | undefined } | undefined;
  let slideModeViewport: SlideViewport | null | undefined;
  let slideEditorSelection: SlideNativeSelection | undefined;
  let slideCompanion: ReturnType<typeof openSlideCompanion> | undefined;
  let slideSorter: ReturnType<typeof openSlideSorter> | undefined;
  const slideSelectionKey = savedSlide + ':selection';
  let returnFromSlideReading = false;
  let slideSection: string | undefined;
  let slideNavigationView: SlideNavigation | undefined;
  let updateSlideRulers: (() => void) | undefined;
  // Page painters remain attached while a save only advances the file version.
  // Do not rebind a painter with an outstanding resource request.
  let mountedSlidePages: { revision: number; astRevision: number | undefined; pending: number; pages: HTMLElement[] } | undefined;
  host.addEventListener('keydown', event => {
    if (event.key !== 'Escape' || event.isComposing || event.defaultPrevented || !returnFromSlideReading
      || session.document?.mode !== 'read' || session.switchingMode || window.document.fullscreenElement
      || window.document.querySelector('dialog[open], .popover .menu') || !window.getSelection()?.isCollapsed) return;
    event.preventDefault();
    event.stopPropagation();
    mode.click();
  }, { signal: lifetime });
  const slideViews = createSlideViewControls(app, view, { ...session.panes, notes: editor.notes, signal: lifetime }, {
    currentSlide, search: slideSearch, printDocument, saveCurrentAs, presentSlides, showSlideSorter,
    showSlideCompanion, comments: editor.comments,
  });

  // Let a property editor commit on close before its focus returns to the
  // canvas. The read-only controls return focus to the invoking button.
  propertiesTitle.querySelector('button')?.addEventListener('pointerdown', event => {
    const active = document.activeElement;
    if (event.button === 0 && active instanceof HTMLInputElement && properties.contains(active)) event.preventDefault();
  }, { signal: lifetime });

  function closePane(area: 'navigation' | 'properties') {
    const pane = area === 'navigation' ? navigation : properties;
    const restoreFocus = pane.contains(document.activeElement);
    view.toggle(area);
    if (!restoreFocus || !pane.hidden) return;
    if (cursor.editable) editor.focusCurrentSlide(cursor.currentSlideSurface());
    else slideViews.restoreFocus(area);
  }

  function shown(area: OfficeDisplay) {
    return session.display[area] ?? (cursor.editable && (area === 'navigation' || area === 'notes'));
  }

  function layout(showPropertiesWidth: (open: boolean) => void) {
    const master = cursor.editable && Boolean(panes.master);
    const reviewing = !master && panes.inspector === 'comments';
    const close = navigationTitle.querySelector('button');
    if (close) close.hidden = master;
    const wasHidden = navigation.hidden;
    navigation.hidden = !master && !shown('navigation');
    if (wasHidden && !navigation.hidden && !panes.master) slideNavigationView?.sync(text(currentSlide().id), false);
    properties.toggleAttribute('data-slide-format-pane', !master && panes.inspector === 'properties');
    properties.hidden = !shown('properties') || !cursor.editable && !reviewing;
    showPropertiesWidth(!properties.hidden);
    rulerTrack.hidden = !master;
    updateSlideRulers?.();
    workspace.dataset.grid = String(cursor.editable && shown('grid'));
    const notesHidden = editor.notes.hidden;
    slideViews.sync(master, reviewing && !properties.hidden);
    if (!editor.notes.hidden && mountedSlidePages && (notesHidden || slideViewport?.mode !== session.document?.mode)) {
      renderSlideNotes();
    }
  }

  function rememberSelection() {
    const { shapes: ids, cell, cellEnd } = cursor;
    if (ids.length) localStorage.setItem(slideSelectionKey, JSON.stringify({ slideId: currentSlide().id, ids, cell, cellEnd }));
    else localStorage.removeItem(slideSelectionKey);
  }

  function storedSelection(target: Fields) {
    try {
      const stored: unknown = JSON.parse(localStorage.getItem(slideSelectionKey) ?? '{}');
      const selected = obj(stored);
      if (selected.slideId === target.id && isList(selected.ids)) {
        const ids = selected.ids.filter((id: unknown): id is string => typeof id === 'string');
        return omitUndefined({ ids, cell: text(selected.cell) || undefined, cellEnd: text(selected.cellEnd) || undefined });
      }
    } catch { /* Ignore a damaged selection record. */ }
    return undefined;
  }

  function assignSelection(selected?: ReturnType<typeof slideFocus.available>) {
    cursor.shapes = selected?.ids ?? [];
    cursor.cell = selected?.cell;
    cursor.cellEnd = selected?.cellEnd;
    cursor.chart = selected?.chart;
  }

  function restoreSelection(item: Fields, editable: boolean) {
    assignSelection(editable ? slideFocus.recall(item) : undefined);
    if (editable) rememberSelection();
    delete cursor.range;
    slideFocus.paintText();
  }

  function slideViewSource() {
    const base = cursor.presentation;
    return { name: session.document?.name ?? tab.name, ...deckDimensions(obj(base.slideSize)),
      pages: list(base.slides).map(item => ({ id: text(item.id), label: slideTitle(item), hidden: item.hidden === true })),
      sections: list(base.sections) };
  }
  function showSlideCompanion(): void {
    if (slideCompanion?.dialog.open) {
      slideCompanion.dialog.focus();
      return;
    }
    if (!session.document) return;
    slideCompanion = openSlideCompanion(app, {
      source: slideViewSource, active: cursor.slide + 1, workspace, key: savedSlide, parent: lifetime,
      canvas: index => {
        const base = cursor.presentation;
        return createSlideCanvas(app, base, itemAt(list(base.slides), index));
      },
      render: (index, navigate, surface, signal) => {
        if (!session.document) return;
        const base = cursor.presentation;
        return renderSlidePage(base, itemAt(list(base.slides), index), 'companion', surface, signal,
          session.document.revision, session.document.astRevision, navigate);
      },
    });
  }
  function showSlideSorter(): void {
    if (slideSorter?.dialog.open || session.document?.mode !== 'edit') return;
    slideSorter = openSlideSorter(app, {
      source: slideViewSource, active: cursor.slide + 1, parent: lifetime,
      render: index => {
        const base = cursor.presentation;
        return thumbnail(base, itemAt(list(base.slides), index));
      },
      navigate: view.navigate,
      isCollapsed: id => slideNavigationView?.isCollapsed(id) ?? false,
      setCollapsed: (id, hide) => slideNavigationView?.setCollapsed(id, hide),
      apply: async (commands, roster, intent) => {
        if (await operations.edit(commands, roster, intent) && intent) {
          return { ids: [...thumbnails.ids], active: text(currentSlide().id) };
        }
        return undefined;
      },
    });
  }

  function mount(state: View, signal: AbortSignal) {
    const editable = state.mode === 'edit';
    if (editable) documentRoot.removeAttribute('role');
    else documentRoot.setAttribute('role', 'document');
    documentRoot.setAttribute('aria-label', state.name);
    const { revision, astRevision } = state;
    const base = cursor.presentation;
    if (editable && panes.master) {
      mountSlideMasterView(app, base, navContent, documentRoot, panes.master, tools, signal,
        item => thumbnail(base, item), switchSlideMaster, shapeId => {
          if (panes.master) {
            if (shapeId === undefined) delete panes.master.shapeId;
            else panes.master.shapeId = shapeId;
          }
          syncRibbon();
        });
      syncDisplay();
      return;
    }
    delete panes.master;
    const size = obj(base.slideSize);
    const { width, height } = deckDimensions(size);
    const slides = list(base.slides);
    const select = element('select', 'slide-picker');
    select.setAttribute('aria-label', app.tr('slideNavigator'));
    select.append(...slides.map((item, index) => new Option(String(index + 1) + ' ' + slideTitle(item), String(index + 1))));
    const pages = slides.map(item => createSlideCanvas(app, base, item));
    const mounted = { revision, astRevision, pending: 0, pages };
    mountedSlidePages = mounted;
    const paintPage = async (item: Fields, thumbnail: boolean, paper: HTMLElement, signal: AbortSignal) => {
      mounted.pending++;
      try { await renderSlidePage(base, item, thumbnail, paper, signal, mounted.revision, astRevision) }
      finally { mounted.pending-- }
    };
    if (editable) updateSlideRulers = mountSlideRulers(app, ruler, center, documentRoot, () => pages[cursor.slide], size,
      () => cursor.shapes, signal);
    const pagesView = mountSlidePages(app, documentRoot, pageTools, pages, {
      initial: cursor.slide + 1, signal, modeKey: savedSlide + (editable ? ':edit-mode' : ':mode'), defaultMode: editable ? 'single' : 'continuous',
      populate: (index, signal) => paintPage(itemAt(slides, index - 1), false, itemAt(pages, index - 1), signal),
      cancelObsoletePages: !editable,
      rememberSlideViewport: true,
      ...optionalField('initialSlideViewport', slideModeViewport),
      slideWorkspace: editable, ...optionalField('slideZoomTools', editable ? slideViews.zoomTools : undefined),
      slideSize: { width: width / 9525, height: height / 9525 },
      beforeSelect: index => editor.leavePage(pages[index - 1], text(slides[index - 1]?.id), editable),
      select: index => {
        const changed = cursor.slide !== index - 1;
        if (changed) {
          cursor.pageChoice++;
          slideSearch.forget();
        }
        const previous = changed ? pages[cursor.slide] : undefined;
        cursor.slide = index - 1;
        const id = slides[cursor.slide]?.id;
        editor.pageChanged(typeof id === 'string' ? id : undefined, changed);
        if (editable) for (const [pageIndex, surface] of pages.entries()) {
          surface.toggleAttribute('data-slide-animation-current', pageIndex === cursor.slide);
        }
        select.value = String(index);
        localStorage.setItem(savedSlide, String(cursor.slide));
        const activeSlideId = text(slides[cursor.slide]?.id);
        if (session.document?.path && activeSlideId) localStorage.setItem(slideBookmark(session.document.path), activeSlideId);
        for (const item of navContent.querySelectorAll<HTMLElement>('[data-slide-number]')) {
          if (Number(item.dataset.slideNumber) === index) item.setAttribute('aria-current', 'page');
          else item.removeAttribute('aria-current');
        }
        if (changed) {
          slideNavigationView?.pageChanged(index);
          selectSlideSection(undefined);
          restoreSelection(itemAt(slides, cursor.slide), editable);
          editor.paintSelection(previous, pages[cursor.slide]);
        }
        editor.syncSummary();
        updateSlideRulers?.();
      },
    });
    const jumpToSlide = pagesView.jump;
    select.addEventListener('change', () => jumpToSlide(Number(select.value)));
    slideViews.attachPages(editable, select);

    slideViewport = { mode: state.mode, remember: pagesView.rememberViewport, preserve: pagesView.preserveViewport,
      measure: pagesView.measureViewport };
    if (slideSection && !list(base.sections).some(section => section.id === slideSection)) slideSection = undefined;
    function selectSlideSection(id: string | undefined): void {
      if (slideSection === id) return;
      slideSection = id;
      for (const header of navContent.querySelectorAll<HTMLElement>('[data-slide-section]')) {
        if (header.dataset.slideSection === id) header.setAttribute('aria-current', 'true');
        else header.removeAttribute('aria-current');
      }
      scheduleRibbon();
    }
    const roster = operations.roster().signature;
    slideNavigationView = mountSlideNavigation(app, navigation, navContent, base, {
      key: savedSlide, current: () => cursor.slide, signal,
      jump: index => { selectSlideSection(undefined); jumpToSlide(index) },
      ...(editable ? { activeSection: () => slideSection, selectSection: selectSlideSection,
        edit: {
          selection: thumbnails, present: () => presentSlides('current'), importFromFile: importSlidesFromFile,
          apply: async (commands, intent) => { await operations.edit(commands, roster, intent) },
          copy: async (ids, active) => { await operations.copy(ids, active) },
          cut: (ids, active) => operations.cut(ids, active, roster),
          paste: position => operations.paste(position, roster),
          formatBackground: editor.formatBackground,
          saveBackground: editor.saveBackground,
          replaceBackground: (anchor, ids, active) => {
            const before = session.document?.revision;
            chooseFile(['更换背景图片', 'Change background picture'], anchor, ['png', 'jpg', 'jpeg', 'gif'], async data => {
              const background = { mode: 'stretch', mimeType: data.mime, dataBase64: data.base64 } as const;
              await operations.edit(ids.map(slideId => ({ kind: 'presentation.setSlideBackgroundImage', slideId, background })),
                roster, { kind: 'retain', active }, before);
            });
          },
        },
      } : {}),
      thumbnail: item => {
        const paper = createSlideCanvas(app, base, item);
        return { paper, render: signal => paintPage(item, true, paper, signal) };
      },
    });
    renderSlideNotes();
    return jumpToSlide;
  }

  function retainPages(source: View) {
    const projection = mountedSlidePages;
    if (!projection || projection.revision !== source.revision || projection.astRevision !== source.astRevision) return;
    return (latest: View) => {
      if (projection !== mountedSlidePages || projection.pending || editor.hasDraft() || panes.master || slideCompanion?.dialog.open || slideSorter?.dialog.open) return false;
      projection.revision = latest.revision;
      const advance = (surface: HTMLElement) => {
        if (surface.dataset.documentRevision === String(source.revision) && surface.dataset.astRevision === String(latest.astRevision))
          surface.dataset.documentRevision = String(latest.revision);
      };
      projection.pages.forEach(advance);
      navContent.querySelectorAll<HTMLElement>('.slide-surface[data-document-revision]').forEach(advance);
      return true;
    };
  }

  function prepareReload(value: { document: View; content: Fields }) {
    const thumbnailFocus = editor.focusedSlideThumbnail();
    const canvasFocus = window.document.activeElement instanceof HTMLElement
      && documentRoot.contains(window.document.activeElement) ? window.document.activeElement.dataset : undefined;
    if (value.document.path && session.document?.path !== value.document.path) rememberPresentation(app, tab, value.document.path);
    const current = !session.document && value.document.path && localStorage.getItem(savedSlide) === null
      ? localStorage.getItem(slideBookmark(value.document.path)) : text(currentSlide().id);
    const slides = list(obj(value.content.presentation).slides);
    const index = slides.findIndex(item => item.id === current);
    // Clamp a deleted last page before mounting the workspace. The
    // automatic clamp must not count as a new user navigation and
    // suppress restoring the thumbnail focus after a roster command.
    cursor.slide = index >= 0 ? index : Math.min(cursor.slide, Math.max(0, slides.length - 1));
    if (value.document.mode === 'edit') {
      const target = slides[cursor.slide] ?? {};
      const selection = !session.document && storedSelection(target);
      assignSelection(slideFocus.available(target, selection || omitUndefined({
        ids: cursor.shapes, cell: cursor.cell, cellEnd: cursor.cellEnd, chart: cursor.chart,
      }), true));
    }
    return (changed: boolean) => {
      if (thumbnailFocus) slideNavigationView?.sync(thumbnailFocus);
      if (changed) {
        if (slideCompanion?.dialog.open) slideCompanion.refresh();
        if (slideSorter?.dialog.open) slideSorter.refresh();
      }
      if (canvasFocus?.slideCell || canvasFocus?.slideShape || canvasFocus?.documentPage) {
        const surface = cursor.currentSlideSurface();
        const cell = canvasFocus.slideCell && surface?.querySelector<HTMLElement>('[data-slide-cell="' + CSS.escape(canvasFocus.slideCell) + '"]');
        const shape = canvasFocus.slideShape && [...surface?.querySelectorAll<HTMLElement>('[data-slide-shape]') ?? []]
          .find(item => item.dataset.slideShape === canvasFocus.slideShape);
        (cell || shape || surface)?.focus({ preventScroll: true });
      }
    };
  }

  function captureMode(edit: boolean) {
    slideViewport?.remember();
    slideModeViewport = slideViewport?.measure() ?? null;
    if (!edit) slideEditorSelection = slideFocus.capture();
  }
  function beginModeChange() {
    const selectionChoice = cursor.selectionChoice;
    editor.deactivate();
    return (edit: boolean) => {
      if (returnFromSlideReading) {
        if (edit) returnFromSlideReading = false;
        documentRoot.focus({ preventScroll: true });
      }
      if (edit && slideEditorSelection && selectionChoice === cursor.selectionChoice
        && currentSlide().id === slideEditorSelection.slideId) {
        slideFocus.restore(omitUndefined({ ...slideEditorSelection, ...slideFocus.available(currentSlide(), slideEditorSelection) }));
      }
    };
  }
  function resetPages() {
    slideSearch.clear();
    mountedSlidePages = undefined;
    if (slideViewport && slideViewport.mode === session.document?.mode) slideViewport.remember();
    slideViewport = undefined;
    slideNavigationView = undefined;
    updateSlideRulers = undefined;
  }

  return {
    views: slideViews, mount, retainPages, resetPages, prepareReload, captureMode, beginModeChange,
    rememberSelection, showSlideCompanion, showSlideSorter,
    syncThumbnails(focus?: string) { slideNavigationView?.sync(focus) },
    foldSections(ids: readonly string[], hide: boolean) {
      for (const id of ids) slideNavigationView?.setCollapsed(id, hide);
      if (!hide) slideNavigationView?.sync(text(currentSlide().id), false);
    },
    arrangeViews(mode: SlideWindowArrangement) {
      showSlideCompanion();
      slideCompanion?.arrange(mode);
    },
    readMode() {
      if (session.switchingMode || mode.disabled) return;
      returnFromSlideReading = true;
      mode.click();
    },
    resetControls(editable: boolean) {
      slideViews.reset(editable && !panes.master);
    },
    shown, layout, closePane,
    get section() { return slideSection },
    get sorting() { return Boolean(slideSorter?.dialog.open) },
    preserveViewport() { return slideViewport?.preserve() },
    leave() {
      slideViewport?.remember();
      slideViews.dismiss();
    },
    refreshRulers() { updateSlideRulers?.() },
    clearMode() { slideModeViewport = undefined },
  };
}
