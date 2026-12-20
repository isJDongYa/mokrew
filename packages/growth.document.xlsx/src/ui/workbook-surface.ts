import { createWorkbookTransactions } from './workbook-transactions.js';
import { object, type Fields } from '@mokrew/contracts/field-values';
import type { MenuAction } from '@mokrew/workbench/ui/elements';
import type { createOfficeRibbon } from '@mokrew/document/ui/office-ribbon';
import type { OfficeView } from '@mokrew/document/ui/office-workbench';
import { createSheetSelectionActions } from './sheet-selection-actions.js';
import { createSheetTransfer } from './sheet-transfer.js';
import { createSheetSearch } from './sheet-search.js';
import { createWorkbookEditing } from './workbook-editing.js';
import { createWorkbookRibbon } from './workbook-ribbon.js';
import type { SheetSelection, WorkbookContext } from './sheet-workbench.js';
import { createSheetCompanion } from './sheet-companion.js';
import { clearSheetSelection, editSheetHyperlink, sheetCellMenu, sheetQuickFormat, type SheetMenuExtras } from './sheet-edit-controls.js';
import { sheetPictureContext } from './sheet-picture-import.js';
import { openTabMenu } from './sheet-tab-menu.js';
import { mountSheetView } from './sheet-view.js';
import { workbookView } from './workbook-view.js';

type Options = Parameters<typeof mountSheetView>[3];
type Host = {
  shared: WorkbookContext;
  view: OfficeView;
  file: Parameters<typeof createWorkbookEditing>[3];
  search: Parameters<typeof createSheetSearch>[1];
  officeRibbon: Pick<ReturnType<typeof createOfficeRibbon>, 'current' | 'activate'>;
  workspace: HTMLElement;
  syncRibbon(): void;
  current(): number;
  companion(): ReturnType<typeof createSheetCompanion> | undefined;
  selected(selection?: SheetSelection): void;
  select(index: number): void;
  reference(cell: HTMLElement): MenuAction | undefined;
};
type Page = Pick<Options, 'editable' | 'signal' | 'revision' | 'picture'
  | 'circledValidationSheets' | 'statusTools'>;

// Per-document state survives grid remounts. Commands and reads below belong
// to one revision and use the same workbook source as the companion window.
export function createWorkbookSurface(host: Host) {
  const { shared, officeRibbon } = host;
  const { app, ribbon, tab, storage, pictureUrl } = shared;
  const actions = createSheetSelectionActions(shared);
  const search = createSheetSearch(shared, host.search);
  const copySheet = createSheetTransfer(shared, tab, shared.scope, shared.lifetime);
  const { view, clipboard, close } = createWorkbookEditing(shared, host.view, actions, host.file);
  const { tools, localData } = view;
  const { review, tabs, pivot, palette, format } = createWorkbookRibbon(shared, view, actions, search, clipboard);
  let grouped: string[] = [];
  let beforeDrawing: string | undefined;
  let drawing: Fields | undefined;
  let toggleFilter: (() => void) | undefined;
  let extras: SheetMenuExtras | undefined;

  const edits = createWorkbookTransactions(shared, actions.audit.clear, () => { drawing = undefined });
  app.worksheetBeforeSave.set(shared.scope.id, edits.flushZoom);
  shared.lifetime.addEventListener('abort', () => {
    if (app.worksheetBeforeSave.get(shared.scope.id) === edits.flushZoom) app.worksheetBeforeSave.delete(shared.scope.id);
  }, { once: true });

  function selectDrawing(value?: Fields) {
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

  function mount(root: HTMLElement, toolbar: HTMLElement, page: Page) {
    const { editable, signal, revision, picture } = page;
    const { source: workbook, finalized, tabCommands, duplicateName, reservedNames, initial, calculation } =
      workbookView(shared.workbook, { signal, revision, storage, editable, request: shared.read, dispatch: tools.dispatch });
    const source = {
      ...workbook, current: host.current, picture, pictureUrl,
      comparisonChanged: () => shared.grid?.refreshComparison(), focusPrimary: () => shared.grid?.focus(),
    };
    if (!editable) grouped = [];
    const writable = editable && !finalized;
    const pictureMenu = sheetPictureContext(view, () => shared.selection, fields => source.read(fields,signal),
      change => shared.grid?.pickLocalRange(change), pictureUrl);
    const { selection, drawing: retainDrawing } = edits.consumeRestore();
    const grid = mountSheetView(app, root, toolbar, {
      ...page, ...source, retainDrawing, zoomEdits: edits.zoomEdits,
      spell: window.mokrew?.checkSpelling ? review.spell : undefined,
      downloadAttachment: view.sheetAttachment,
      openLocalLink: path => app.openPath(path, tab.workspaceId, undefined, tab),
      openAnnotation: (anchor, sheetId, cell) => review.annotations(anchor, 'view', { sheet: sheetId, cell }),
      reservedNames, initial, calculation, storage, finalized, editable: writable,
      companion: mode => host.companion()?.open(mode), companionControls: host.companion,
      compareTo: own => host.companion()?.compareTo(own),
      auditFormula: actions.audit.run, traces: editable ? actions.audit.traces : [],
      ...(editable && finalized ? { resumeEditing: () => tools.dispatch({ kind:'workbook.setFinal', final:false }) } : {}),
      select(index) {
        if (host.current() !== index) edits.navigate();
        host.select(index);
      }, commit: actions.commit,
      commitValue: (sheetId,cell,value) => shared.write({ kind:'sheet.setCell', sheet:sheetId, cell, value }),
      selected(value) {
        host.selected(value);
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
      drawing: selectDrawing, tabCommands,
      ...(editable ? {
        group: { sheets:grouped, changed:ids => { grouped = ids } },
        clearTrace: actions.audit.clear,
        axisCommand: shared.dispatch,
        resizeTable: (sheetId,tableId,range) => shared.dispatch({ kind:'sheet.manageStructuredTable', action:'resize', sheetId, tableId, range }),
        sheetTools: (anchor,item,named) => openTabMenu({
          view, commands:tabCommands, order:shared.sheets(), finalized, duplicateName, copyTo:copySheet,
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
    return {
      grid,
      restore(notify: () => void, focus: boolean) {
        // Selecting cells clears object focus. The object must be restored last.
        if (selection) grid.restoreSelection(selection);
        notify();
        grid.setPainter(actions.painter);
        if (retainDrawing) grid.restoreDrawing();
        else if (focus) grid.focus();
      },
      companion: (center: HTMLElement) => createSheetCompanion(app,center,storage + ':companion',source),
    };
  }

  return {
    mount, actions, search, localData, review, close,
    tabs: () => tabs(drawing, bindMenus),
    edits,
  };

  function bindMenus(toggle: () => void, menu: SheetMenuExtras) {
    toggleFilter = toggle;
    extras = menu;
  }
}
