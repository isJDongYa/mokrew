import { object, type Fields } from '@mokrew/contracts/field-values';
import type { MenuAction } from '@mokrew/workbench/ui/elements';
import type { createOfficeRibbon, OfficeTools } from '@mokrew/document/ui/office-ribbon';
import type { createSheetClipboard } from './sheet-clipboard.js';
import type { SheetPalette } from './sheet-format-pickers.js';
import type { createSheetSelectionActions } from './sheet-selection-actions.js';
import type { SelectionHost, SheetSelection, SheetWorkbench } from './sheet-workbench.js';
import { createSheetCompanion } from './sheet-companion.js';
import { clearSheetSelection, editSheetHyperlink, sheetCellMenu, sheetQuickFormat, type SheetMenuExtras } from './sheet-edit-controls.js';
import { sheetPictureContext } from './sheet-picture-import.js';
import { openTabMenu } from './sheet-tab-menu.js';
import { mountSheetView, type SheetViewAnchor } from './sheet-view.js';
import { workbookView } from './workbook-view.js';

type Options = Parameters<typeof mountSheetView>[3];
type Grid = ReturnType<typeof mountSheetView>;
type Host = {
  shared: SelectionHost;
  view: SheetWorkbench;
  tools: OfficeTools;
  actions: ReturnType<typeof createSheetSelectionActions>;
  clipboard: ReturnType<typeof createSheetClipboard>;
  officeRibbon: Pick<ReturnType<typeof createOfficeRibbon>, 'current' | 'activate'>;
  workspace: HTMLElement;
  storage: string;
  syncRibbon(): void;
  current(): number;
  grid(): Grid | undefined;
  companion(): ReturnType<typeof createSheetCompanion> | undefined;
  selected(selection?: SheetSelection): void;
  pivot(selection?: SheetSelection): void;
  select(index: number): void;
  palette(selection: SheetSelection): SheetPalette;
  reference(cell: HTMLElement): MenuAction | undefined;
  format: NonNullable<Options['numberFormat']>;
  copySheet: Parameters<typeof openTabMenu>[0]['copyTo'];
};
type Page = Pick<Options, 'editable' | 'signal' | 'revision' | 'picture' | 'pictureUrl' | 'retainDrawing'
  | 'circledValidationSheets' | 'zoomEdits' | 'spell' | 'statusTools' | 'downloadAttachment' | 'openLocalLink' | 'openAnnotation'>;

// Per-document state survives grid remounts. Commands and reads below belong
// to one revision and use the same workbook source as the companion window.
export function createWorkbookSurface(host: Host) {
  const { shared, view, tools, actions, clipboard, officeRibbon, storage } = host;
  const { app, ribbon } = shared;
  let grouped: string[] = [];
  let beforeDrawing: string | undefined;
  let drawing: Fields | undefined;
  let toggleFilter: (() => void) | undefined;
  let extras: SheetMenuExtras | undefined;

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
    const { editable, signal, revision, picture, pictureUrl } = page;
    const { source: workbook, finalized, tabCommands, duplicateName, reservedNames, initial, calculation } =
      workbookView(shared.workbook, { signal, revision, storage, editable, request: shared.read, dispatch: tools.dispatch });
    const source = {
      ...workbook, current: host.current, picture, pictureUrl,
      comparisonChanged: () => host.grid()?.refreshComparison(), focusPrimary: () => host.grid()?.focus(),
    };
    if (!editable) grouped = [];
    const writable = editable && !finalized;
    const pictureMenu = sheetPictureContext(view, () => shared.selection, fields => source.read(fields,signal),
      change => host.grid()?.pickLocalRange(change), pictureUrl);
    const grid = mountSheetView(app, root, toolbar, {
      ...page, ...source, reservedNames, initial, calculation, storage, finalized, editable: writable,
      companion: mode => host.companion()?.open(mode), companionControls: host.companion,
      compareTo: own => host.companion()?.compareTo(own),
      auditFormula: actions.audit.run, traces: editable ? actions.audit.traces : [],
      ...(editable && finalized ? { resumeEditing: () => tools.dispatch({ kind:'workbook.setFinal', final:false }) } : {}),
      select: host.select, commit: actions.commit,
      commitValue: (sheetId,cell,value) => shared.write({ kind:'sheet.setCell', sheet:sheetId, cell, value }),
      selected(value) {
        host.selected(value);
        shared.scheduleRibbon();
        if (writable) host.pivot(value);
      },
      clipboardSource: clipboard.source, clearClipboardSource: clipboard.clear, pictureMenu,
      cellMenu(anchor,cell,selection) {
        sheetCellMenu(tools,anchor,selection,{ ...actions.protection(selection.sheet), readOnly:!writable },clipboard,
          () => host.format(cell,selection),host.palette(selection),host.reference(cell),
          pictureMenu(selection.sheet,selection.ranges ?? [selection.range]),
          writable ? extras?.(cell,selection,() => host.grid()?.pickExistingText(cell)) : undefined);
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
          view, commands:tabCommands, order:shared.sheets(), finalized, duplicateName, copyTo:host.copySheet,
          theme:object(shared.workbook.theme), tabSize:() => host.grid()?.tabSize() ?? 12, setTabSize:n => host.grid()?.setTabSize(n),
        },anchor,item,named),
      } : {}),
      ...(writable ? {
        numberFormat: host.format,
        copyNative: clipboard.copy, cutNative: clipboard.cut, pasteNative: () => clipboard.paste('all'), copyChart: clipboard.copyChart,
        editHyperlink: (anchor,sheetId,range,link) => editSheetHyperlink(tools,anchor,sheetId,range,link),
        clearCells: selection => clearSheetSelection(tools,selection),
        quickFormat: selection => sheetQuickFormat(tools,selection,actions.protection(selection.sheet),host.palette(selection)),
        toggleFilter: () => toggleFilter?.(),
        painter: { active:() => Boolean(actions.painter), cancel:actions.cancelPainting, apply:actions.paint },
        transfer: actions.transfer, fill: actions.dragFill, smartFill: gesture => actions.smartFill(shared.selection,gesture),
      } : {}),
    });
    return {
      grid,
      restore(selection: SheetViewAnchor | undefined, notify: () => void, focus: boolean) {
        // Selecting cells clears object focus. The object must be restored last.
        if (selection) grid.restoreSelection(selection);
        notify();
        grid.setPainter(actions.painter);
        if (page.retainDrawing) grid.restoreDrawing();
        else if (focus) grid.focus();
      },
      companion: (center: HTMLElement) => createSheetCompanion(app,center,storage + ':companion',source),
    };
  }

  return {
    mount, get drawing() { return drawing },
    relocateChart() { drawing = undefined },
    bindMenus(toggle: () => void, menu: SheetMenuExtras) { toggleFilter = toggle; extras = menu },
  };
}
