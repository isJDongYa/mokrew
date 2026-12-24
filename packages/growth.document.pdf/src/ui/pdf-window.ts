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
import { pdfId } from './pdf-edit.js';
import type { OfficeDisplay } from '@mokrew/document/ui/office-workbench';
import { setOptionalField, optionalField, numeric, object, records } from '@mokrew/contracts/field-values';
import type { createOfficeRibbon } from '@mokrew/document/ui/office-ribbon';
import type { Tab } from '@mokrew/workbench/workbench';
import { updateIconButton } from '@mokrew/workbench/ui/elements';
import { pdfConversationAnchor, revealPdfAnchor } from './pdf-conversation.js';
import type { PdfNavigationSection } from './pdf-page-organization.js';
import type { PdfSelection } from './pdf-selection.js';
import type { PdfViewLocation } from './pdf-reader.js';
import type { PdfSearchState } from './pdf-search.js';
import type { createPdfProjection } from './pdf-projection.js';
import type { pdfRibbon } from './office-pdf.js';
import type { PdfEditing, PdfSession } from './pdf-workspace.js';

export type WindowControls = {
  officeRibbon: ReturnType<typeof createOfficeRibbon>;
  quickPrint: HTMLButtonElement;
  mode: HTMLButtonElement;
  quickSave: HTMLButtonElement;
  undo: HTMLButtonElement;
  redo: HTMLButtonElement;
  readonly loading: boolean;
  display: Partial<Record<OfficeDisplay,boolean>>;
  displayKey: string;
  navigation: HTMLElement;
  properties: HTMLElement;
  ruler: HTMLElement;
  redraw(): void;
  syncDisplay(): void;
};

// Switching tabs unmounts the panel. Restore layout across revisions, but only restore targets on an exact revision.
const views = new WeakMap<Tab, {
  id: string; revision: number; mode: 'read'|'edit'; ribbon: string;
  target: PdfSelection; location?: PdfViewLocation;
  filling: boolean; section?: PdfNavigationSection; search: PdfSearchState;
}>();

export function createPdfWindow(session: PdfSession, controls: WindowControls, editing: PdfEditing,
    tabs: () => ReturnType<typeof pdfRibbon>, mount: ReturnType<typeof createPdfProjection>) {
  const {app, tab, host, ribbon, documentRoot, lifetime, find} = session;
  const {officeRibbon, quickPrint, mode, quickSave, undo, redo} = controls;
  const {tools, inspector, content, edits, objects, clipboard, navigation} = editing;
  let restoredTab: string | undefined;
  let language = app.language;

  function leave() {
    const {document, reader, selection} = session;
    if (!document || !reader) return;
    views.set(tab, {
      id:document.id, revision:document.revision, mode:document.mode, ribbon:officeRibbon.selectedTab,
      target:selection, location:reader.location(), ...optionalField('section', navigation.section),
      filling:tools.mode.filling, search:editing.find.capture(),
    });
  }
  function publish() {
    const {document, selection} = session;
    if (!document) return;
    if (selection.annotation) {
      const annotation = records(session.snapshot.annotationIndex).find(item => item.id === selection.annotation?.id);
      session.selection = annotation ? {...selection, annotation} : {page:session.page};
    }
    const saved = views.get(tab);
    if (!saved) return;
    views.delete(tab);
    if (saved.id !== document.id || saved.mode !== document.mode) return;
    const sameRevision = saved.revision === document.revision;
    restoredTab = saved.ribbon;
    tools.mode.filling = saved.filling;
    navigation.section = saved.section;
    if (sameRevision) {
      setOptionalField(edits.pending, 'location', saved.location);
      session.focusPage(saved.location?.page ?? saved.target.page);
    }
    session.selection = sameRevision && saved.target.page === session.page ? saved.target : {page:session.page};
    return (signal:AbortSignal) => editing.find.restore(saved.search, sameRevision, signal);
  }

  function relabel() {
    const {reader} = session;
    if (lifetime.aborted || controls.loading || language === app.language || !reader || reader.hasTextEdit()
      || documentRoot.matches('[data-pdf-drawing],[data-pdf-cropping],[data-pdf-markup]')
      || documentRoot.querySelector('.pdf-note-placement,.pdf-widget-placement,.pdf-link-placement')) return;
    const focused = documentRoot.ownerDocument.activeElement;
    if (focused instanceof HTMLElement && documentRoot.contains(focused) && focused.matches('input,textarea,select,[contenteditable]')) return;
    edits.pending.location = reader.location();
    edits.pending.target = session.selection;
    delete mode.dataset.selected;
    find.placeholder = app.tr('search');
    find.setAttribute('aria-label', find.placeholder);
    updateIconButton(quickSave,app.tr('save'),'save');
    updateIconButton(undo,app.tr('undo'),'undo-2');
    updateIconButton(redo,app.tr('redo'),'redo-2');
    navigation.relabel();
    editing.find.relabel(controls.redraw);
  }
  const observer = new MutationObserver(relabel);
  observer.observe(documentRoot.ownerDocument.documentElement, {attributes:true,attributeFilter:['lang']});
  lifetime.addEventListener('abort', () => observer.disconnect(), {once:true});
  host.addEventListener('focusout', () => {
    if (language !== app.language) queueMicrotask(relabel);
  }, {signal:lifetime});

  const {display, displayKey, ruler, properties} = controls;
  function shown(area:OfficeDisplay) {
    return area === 'layers' ? navigation.section === 'layers' : display[area] ?? area === 'navigation';
  }
  function layout(showWidth:(active:boolean)=>void) {
    const edit = session.document?.mode === 'edit';
    const ordering = session.snapshot.pdfLegacyPageReorderOnly === true;
    ruler.hidden = ordering || !edit || !shown('ruler');
    navigation.sync(edit, shown('navigation'));
    properties.hidden = ordering || !edit || !shown('properties');
    if (properties.hidden) inspector.suspend();
    showWidth(!properties.hidden);
  }
  function toggle(area:OfficeDisplay) {
    if (area === 'layers') {
      navigation.section = shown(area) ? undefined : 'layers';
    } else if (area === 'navigation' && session.document?.mode === 'read') {
      navigation.section = navigation.section ? undefined : 'thumbnails';
    } else {
      const closeNavigation = area === 'navigation' && Boolean(navigation.section);
      const closing = (area === 'properties' || area === 'navigation') && (shown(area) || closeNavigation);
      if (closeNavigation) navigation.section = undefined;
      display[area] = !closeNavigation && !shown(area);
      localStorage.setItem(displayKey, JSON.stringify(display));
      controls.syncDisplay();
      session.syncRibbon();
      if (closing) {
        documentRoot.focus({preventScroll:true});
        if (!closeNavigation) session.reader?.restoreNativeTextSelection();
      }
      return;
    }
    controls.syncDisplay();
    if (area === 'layers') session.syncRibbon();
    else if (controls.navigation.hidden) documentRoot.focus({preventScroll:true});
  }

  function refreshRibbon() {
    quickPrint.hidden = false;
    quickPrint.disabled = object(session.snapshot.pdfAccess).print === false;
    const items = tabs();
    if (edits.pending.target?.image && officeRibbon.selectedTab === 'picture') restoredTab = 'picture';
    officeRibbon.update(items, false, restoredTab);
    if (!edits.pending.target || items.some(item => item.id === restoredTab)) restoredTab = undefined;
    session.reader?.refreshTool();
    tools.syncStatus();
    session.refresh();
  }

  // Selecting a search result can place a range on the page while the query box still owns Select All.
  find.addEventListener('keydown', event => {
    if (event.isComposing || !(event.ctrlKey || event.metaKey) || event.altKey || event.shiftKey || event.key.toLowerCase() !== 'a') return;
    event.preventDefault();
    event.stopPropagation();
    find.select();
  }, {signal:lifetime});

  function keydown(event:KeyboardEvent) {
    if (event.isComposing || event.defaultPrevented) return;
    const key = event.key.toLowerCase();
    const shortcut = (event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey;
    if (shortcut && key === 'f') {
      event.preventDefault();
      editing.find.open(find.isConnected ? find : ribbon);
      return;
    }
    if (session.document?.mode !== 'edit') return;
    if (shortcut && key === 'h') {
      event.preventDefault();
      editing.find.replace();
      return;
    }
    if (documentRoot.hasAttribute('data-pdf-drawing')) return;
    const {snapshot, selection} = session;
    const {annotation} = selection;
    const access = object(snapshot.pdfAccess);
    const remove = key === 'backspace' || key === 'delete';
    if (documentRoot.dataset.pdfTool === 'annotation' && event.target === documentRoot && remove
      && (annotation?.subtype === 'FreeText' || annotation?.subtype === 'Square')
      && typeof annotation.ref === 'string' && !(numeric(annotation.flags) & (64|128))
      && access.annotate !== false && inspector.selected.size < 2) {
      event.preventDefault();
      event.stopPropagation();
      if (event.repeat || event.altKey || event.metaKey || event.ctrlKey || event.shiftKey) return;
      app.act(() => session.apply({operation:'deleteAnnotation',pageNumber:selection.page,annotationId:pdfId(annotation.id)}));
      return;
    }
    if (documentRoot.dataset.pdfTool !== 'content') return;
    if (event.target !== documentRoot && !(event.target instanceof Element && documentRoot.contains(event.target)
      && event.target.matches('[data-pdf-inline-text-target]'))) return;
    if (shortcut && (key === 'b' || key === 'i')) {
      const style = key === 'b' ? 'bold' : 'italic';
      const button = host.querySelector<HTMLButtonElement>('[data-pdf-style-toggle="' + style + '"]:enabled');
      if (!button) return;
      event.preventDefault();
      event.stopPropagation();
      if (!event.repeat) button.click();
    } else if (remove && selection.textBlocks?.length && !selection.textRange && access.modify !== false
        && snapshot.pdfCertifiedAnnotationsOnly !== true) {
      event.preventDefault();
      content.confirmDelete(session.selectionStatus,selection);
    }
  }

  return {
    leave, publish, relabel, refreshRibbon, keydown, shown, layout, toggle,
    mount(signal:AbortSignal) {
      language = app.language;
      return mount(signal);
    },
    commitTool(tab:string) {
      if (session.document?.mode === 'edit') return session.reader?.commitBeforeToolChange(tools.toolForTab(tab));
      return undefined;
    },
    focusFromFile(row:HTMLElement) {
      if (!lifetime.aborted && documentRoot.isConnected && row === documentRoot.ownerDocument.activeElement
          && row.dataset.path === tab.path && app.activeEditorFile()?.resource === tab.resource) {
        documentRoot.focus({preventScroll:true});
      }
    },
    get drafting() { return session.reader?.hasTextEdit() },
    // Focus restored after Undo or Tab should not pin an unchanged widget to an old AST revision.
    refreshWidget(active:Element | null) {
      return active && !session.reader?.hasTextEdit() && session.reader?.canRefreshWidget(active);
    },
    capture: (target:Element) => pdfConversationAnchor(target, session.selection, session.snapshot.pageSizes),
    reveal: (anchor:Parameters<typeof revealPdfAnchor>[0]) => revealPdfAnchor(anchor, session.reader),
    contextMenu(event:MouseEvent, target:Element) {
      if (!clipboard.openContext(event,target)) objects.openContext(event,target);
    },
  };
}
