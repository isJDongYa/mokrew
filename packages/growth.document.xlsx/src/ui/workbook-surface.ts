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
import type { SelectedDrawing, SheetOfficeView, WorkbookContext } from './sheet-workbench.js';
import { createWorkbookFiles } from './workbook-files.js';
import { button } from '@mokrew/workbench/ui/elements';
import { createWorkbookInput } from './workbook-input.js';
import { revealSheetAnchor, sheetConversationAnchor } from './sheet-conversation.js';
import { connectWorkbookSession } from './workbook-session.js';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { blurOfficeInput } from '@mokrew/document/ui/office-workbench';
import { createSheetInspector } from './sheet-inspector.js';
import { createWorkbookTransactions } from './workbook-transactions.js';
import { optionalField, object, records, type Fields } from '@mokrew/contracts/field-values';
import type { MenuAction } from '@mokrew/workbench/ui/elements';

import { createSheetSelectionActions } from './sheet-selection-actions.js';
import { createSheetTransfer } from './sheet-transfer.js';
import { createSheetSearch } from './sheet-search.js';
import { createWorkbookEditing } from './workbook-editing.js';
import { createWorkbookRibbon } from './workbook-ribbon.js';
import { createSheetCompanion } from './sheet-companion.js';
import { clearSheetSelection, editSheetHyperlink, sheetCellMenu, sheetQuickFormat, type SheetMenuExtras } from './sheet-edit-controls.js';
import { sheetPictureContext } from './sheet-picture-import.js';
import { openTabMenu } from './sheet-tab-menu.js';
import { sheetFormNumbers } from './sheet-form-number.js';
import { mountSheetView } from './sheet-view.js';
import { bindWorkbookFile, workbookStorage, workbookView } from './workbook-view.js';

type Options = Parameters<typeof mountSheetView>[3];
type Host = Parameters<typeof connectWorkbookSession>[1] & Parameters<typeof createSheetInspector>[1]
  & Parameters<typeof createWorkbookFiles>[2] & {
  source: Omit<WorkbookContext, 'selection' | 'grid' | 'sheets' | 'storage' | 'commitInput' | 'remoteRevision' | 'dispatch'>;
  center: HTMLElement;
  mode: HTMLElement;
  renderInspector(): void;
  view: SheetOfficeView;
  file: Parameters<typeof createWorkbookEditing>[3];
  search: Parameters<typeof createSheetSearch>[1];
  workspace: HTMLElement;
  syncRibbon(): void;
  reference(cell: HTMLElement): MenuAction | undefined;
};
type Page = Pick<Options, 'editable' | 'signal' | 'revision' | 'picture'>;

// Per-document state survives grid remounts. Commands and reads below belong
// to one revision and use the same workbook source as the companion window.
export function createWorkbookSurface(host: Host) {
  const { source, officeRibbon } = host;
  const { app, ribbon, tab, pictureUrl, scope, documentRoot, lifetime } = source;
  const viewKey = (mounted?: string) => {
    const key = workbookStorage(app, scope.id, tab.workspaceId, tab.path);
    return tab.path && !tab.localFile && mounted !== key
      ? bindWorkbookFile(app, scope.id, tab.workspaceId, tab.path) : key;
  };
  const initialStorage = viewKey();
  const currentView: Pick<WorkbookContext,'grid'|'selection'> = { grid: undefined, selection: undefined };
  const shared = Object.assign(source, {
    storage: initialStorage, commitInput, remoteRevision: -1, dispatch: host.view.tools.dispatch,
    current: Math.max(0, Number(localStorage.getItem(initialStorage)) || 0),
    ...currentView,

    sheets: () => records(source.workbook.sheets),
  });
  documentRoot.classList.add('sheet-document');
  const inspector = createSheetInspector(shared, host, caption => officeLabel(app, caption));
  const circledValidationSheets = new Set<string>();
  let companion: ReturnType<typeof createSheetCompanion> | undefined;
  const formNumbers = sheetFormNumbers();
  let restoreFocus = false;
  let language = app.language;
  const actions = createSheetSelectionActions(shared);
  const search = createSheetSearch(shared, host.search);
  const input = createWorkbookInput(shared, actions, search, host);
  const copySheet = createSheetTransfer(shared, tab, scope, lifetime);
  const { view, clipboard, close: closeEditing } = createWorkbookEditing(shared, host.view, actions, host.file);
  const { tools } = view;
  const files = createWorkbookFiles(shared, view, host);
  const { review, tabs, pivot, palette, format } = createWorkbookRibbon(shared, view, actions, search, clipboard);
  let grouped: string[] = [];
  let beforeDrawing: string | undefined;
  let drawing: SelectedDrawing | undefined;
  let toggleFilter: (() => void) | undefined;
  let extras: SheetMenuExtras | undefined;

  const edits = createWorkbookTransactions(shared, actions.audit.clear, () => { drawing = undefined });
  const session = connectWorkbookSession(shared, host, edits, actions.audit.clear, files.versions);

  function commitInput(wait = false) {
    if (!shared.grid) {
      blurOfficeInput(shared.host);
      return;
    }
    const pending = shared.grid.commitInput();
    if (pending && !wait) app.act(() => pending);
    return pending;
  }

  async function flush() {
    await commitInput(true);
    await shared.pending;
    if (shared.grid?.hasDraft()) throw new Error(officeLabel(app, ['请先完成工作表输入。', 'Finish the current entry first.']));
  }

  function resetGrid() {
    const active = documentRoot.ownerDocument.activeElement;
    const editing = shared.document?.mode === 'edit';
    formNumbers.reset(editing);
    restoreFocus = editing && !!(active?.matches('.worksheet-scroll') || input.readyCell(active))
      && documentRoot.contains(active);
    if (!editing) actions.reset();
  }

  function identifiedDrawing(value: Fields): value is SelectedDrawing {
    return typeof value.id === 'string';
  }

  function selectDrawing(source?: Fields) {
    const value = source && identifiedDrawing(source) ? source : undefined;
    if (drawing === value) return;
    const same = drawing?.id === value?.id;
    if (value && !drawing) beforeDrawing = officeRibbon.current();
    const panel = host.workspace.querySelector('.sheet-chart-format-panel');
    panel?.remove();
    drawing = value;
    if (!value) {
      if (!beforeDrawing) return shared.scheduleRibbon();
      const restore = beforeDrawing;
      beforeDrawing = undefined;
      host.syncRibbon();
      officeRibbon.activate(restore);
      return;
    }
    const last = officeRibbon.current();
    host.syncRibbon();
    const chart = value.chart && ribbon.querySelector('[data-office-tab="chartDesign"]');
    const keep = same && ['chartDesign','drawing','chartText'].includes(last)
      && ribbon.querySelector('[data-office-tab="' + last + '"]');
    officeRibbon.activate(value.slicer ? 'slicer' : value.editingText ? 'drawingText'
      : chart ? keep ? last : 'chartDesign' : 'drawing');
    if (panel && value.chart && value.partKind !== 'axis' && value.partKind !== 'grid') {
      if (!ribbon.querySelector('[data-format-chart]')) officeRibbon.activate('drawing');
      ribbon.querySelector<HTMLButtonElement>('[data-format-chart]')?.click();
    }
  }

  function mount(page: Page) {
    language = app.language;
    // Save As can keep the panel and its document ID while changing the path.
    const storage = shared.storage = viewKey(shared.storage);
    shared.grid = undefined;
    companion = undefined;
    const { editable, signal, revision, picture } = page;
    const { source: workbook, finalized, tabCommands, duplicateName, reservedNames, initial, calculation } =
      workbookView(shared.workbook, { signal, revision, storage, editable, request: shared.read, dispatch: tools.dispatch });
    const source = {
      ...workbook, current: () => shared.current, picture, pictureUrl,
      comparisonChanged: () => shared.grid?.refreshComparison(), focusPrimary: () => shared.grid?.focus(),
    };
    if (!editable) grouped = [];
    const writable = editable && !finalized;
    const pictureMenu = sheetPictureContext(view, () => shared.selection, fields => source.read(fields,signal),
      change => shared.grid?.pickLocalRange(change), pictureUrl);
    const { selection, drawing: retainDrawing } = edits.consumeRestore();
    const grid = mountSheetView(app, documentRoot, view.pageTools, {
      ...page, ...source, statusTools: session.statusTools, circledValidationSheets, ...optionalField('retainDrawing', retainDrawing), formNumbers, zoomEdits: edits.zoomEdits,
      ...optionalField('spell', window.mokrew?.checkSpelling ? review.spell : undefined),
      downloadAttachment: view.sheetAttachment,
      openLocalLink: path => app.openPath(path, tab.workspaceId, undefined, tab),
      openAnnotation: (anchor, sheetId, cell) => review.annotations(anchor, 'view', { sheet: sheetId, cell }),
      reservedNames, initial, calculation, storage, finalized, editable: writable,
      companion: mode => companion?.open(mode), companionControls: () => companion,
      compareTo: own => companion?.compareTo(own),
      auditFormula: actions.audit.run, traces: editable ? actions.audit.traces : [],
      ...(editable && finalized ? { resumeEditing: () => tools.dispatch({ kind:'workbook.setFinal', final:false }) } : {}),
      select(index) {
        if (shared.current !== index) edits.navigate();
        shared.current = index;
        localStorage.setItem(storage, String(index));
        companion?.primaryChanged();
        host.renderInspector();
      }, commit: actions.commit,
      commitValue: (sheetId,cell,value) => shared.write({ kind:'sheet.setCell', sheet:sheetId, cell, value }),
      selected(value) {
        shared.selection = value;
        session.notify();
        shared.scheduleRibbon();
        if (writable) pivot(value);
      },
      clipboardSource: clipboard.source, clearClipboardSource: clipboard.clear, pictureMenu,
      cellMenu(anchor,cell,selection) {
        sheetCellMenu(tools,anchor,selection,{ ...actions.protection(selection.sheet), readOnly:!writable },clipboard,
          () => format(cell,selection),palette(selection),host.reference(cell),
          pictureMenu(selection.sheet,selection.ranges ?? [selection.range]),
          writable ? extras?.(cell,selection,() => shared.grid?.pickExistingText(cell)) : undefined);
      },
      chartAction(name) {
        officeRibbon.activate('drawing');
        ribbon.querySelector<HTMLButtonElement>('.office-ribbon-body button[aria-label="' + CSS.escape(name) + '"]')?.click();
      },
      drawing: selectDrawing, ...optionalField('tabCommands', tabCommands),
      ...(editable ? {
        group: { sheets:grouped, changed:ids => { grouped = ids } },
        clearTrace: actions.audit.clear,
        axisCommand: shared.dispatch,
        resizeTable: (sheetId,tableId,range) => shared.dispatch({ kind:'sheet.manageStructuredTable', action:'resize', sheetId, tableId, range }),
        sheetTools: (anchor,item,named) => openTabMenu({
          view, ...optionalField('commands', tabCommands), order:shared.sheets(), finalized, duplicateName, copyTo:copySheet,
          theme:object(shared.workbook.theme), tabSize:() => shared.grid?.tabSize() ?? 12, setTabSize:n => shared.grid?.setTabSize(n),
        },anchor,item,named),
      } : {}),
      ...(writable ? {
        numberFormat: format,
        copyNative: clipboard.copy, cutNative: clipboard.cut, pasteNative: () => clipboard.paste('all'), copyChart: clipboard.copyChart,
        editHyperlink: (anchor,sheetId,range,link) => editSheetHyperlink(tools,anchor,sheetId,range,link),
        clearCells: selection => clearSheetSelection(tools,selection),
        quickFormat: selection => sheetQuickFormat(tools,selection,actions.protection(selection.sheet),palette(selection)),
        toggleFilter: () => toggleFilter?.(),
        painter: { active:() => Boolean(actions.painter), cancel:actions.cancelPainting, apply:actions.paint },
        transfer: actions.transfer, fill: actions.dragFill, smartFill: gesture => actions.smartFill(shared.selection,gesture),
      } : {}),
    });
    shared.grid = grid;
    // Selecting cells clears object focus. Restore the object last.
    if (selection) grid.restoreSelection(selection);
    session.notify();
    grid.setPainter(actions.painter);
    if (retainDrawing) grid.restoreDrawing();
    else if (restoreFocus) grid.focus();
    formNumbers.mounted();
    companion = createSheetCompanion(app, host.center, storage + ':companion', source);
  }

  return {
    mount, resetGrid, commitInput, flush, inspector, input, search, files,
    capture: (target: Element) => sheetConversationAnchor(target, shared.selection),
    reveal: (anchor: Parameters<typeof revealSheetAnchor>[0]) => revealSheetAnchor(anchor, shared.grid),
    readingTools() {
      const result = [button(officeLabel(app, ['工作表查找选项', 'Worksheet find options']),
        event => event.currentTarget instanceof HTMLElement && search.show(event.currentTarget), 'list-filter')];
      if (review.hasAnnotations()) result.push(button(officeLabel(app, ['批注与备注', 'Comments and notes']),
        event => event.currentTarget instanceof HTMLElement && review.annotations(event.currentTarget, 'view'), 'messages-square'));
      if (shared.workbook.revisionHistory) result.push(button(officeLabel(app, ['工作簿修订历史', 'Workbook revision history']),
        event => event.currentTarget instanceof HTMLElement && review.revisionHistory(event.currentTarget), 'history'));
      return result;
    },
    prepareRevision: session.prepareRevision, syncStatus: session.syncStatus, observeRevision: session.observeRevision,
    restoreViewport() {
      shared.grid?.restoreViewport();
      companion?.restoreViewport();
    },
    restoreLayoutFocus() {
      if (shared.grid?.hasDraft()) shared.grid.focus();
    },
    languageChanged() {
      if (language === app.language) return false;
      shared.grid?.remember();
      return true;
    },
    close() {
      closeEditing();
      search.pause();
      actions.reset();
    },
    tabs: () => tabs(drawing, bindMenus),
    beginEdit: edits.begin, flushZoom: edits.flushZoom,
  };

  function bindMenus(toggle: () => void, menu: SheetMenuExtras) {
    toggleFilter = toggle;
    extras = menu;
  }
}
