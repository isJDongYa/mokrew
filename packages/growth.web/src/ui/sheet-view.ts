import { intersectsSheetMerge, sheetAddress, sheetAxes, sheetColumn, sheetColumnWidth, sheetRowPoints, sheetCellWritable, sheetLimits, sheetRange, sheetSplitPanes } from '@mokrew/document/sheet-layout';
import type { SheetLayout, SheetMerge, SheetPageBoundary, SheetPaneName, SheetProtectionRanges, SheetView } from '@mokrew/document/sheet-layout';
import { cycleXlsxFormulaReference, xlsxFormulaPointSpan } from '@mokrew/document/xlsx/formula-entry';
import type { FormulaSpan } from '@mokrew/document/xlsx/formula-entry';
import { button, cursor, element, icon, input } from './dom.js';
import { mountZoomControls } from './document-pages.js';
import { mountSheetPrint } from './sheet-print-view.js';
import { applySheetCell, scalar } from './sheet-cell.js';
import type { SheetCellSize } from './sheet-cell.js';
import { createSheetOverflow, positionSheetOverflow } from './sheet-overflow.js';
import { sheetFormulaAssist } from './sheet-formula-assist.js';
import { readR1C1Address, readR1C1Formula, r1c1Address, r1c1FormulaReferences, showR1C1Formula } from './sheet-reference-notation.js';
import { sheetAxisFit, sheetAxisSizes, sheetAxisVisibility, sheetDimensionDrag } from './sheet-dimensions.js';
import type { SheetAxisCommand, SheetAxisSpan } from './sheet-dimensions.js';
import { mountWorksheetPageBoundaries, moveWorksheetPageBreak, positionWorksheetPageBoundaries } from './sheet-page-boundaries.js';
import type { WorksheetPageBreaks } from './sheet-page-boundaries.js';
import { worksheetFilterControl } from './sheet-filter-tools.js';
import type { WorksheetAutoFilter, WorksheetFilterValue } from './sheet-filter-tools.js';
import type { Cell, SheetRows } from './sheet-cell.js';
import type { Workbench } from './web.js';
import type { SheetSelection } from './office-workbench.js';
import type { Anchor } from './dom.js';
import { worksheetTabInteractions } from './sheet-tab-interactions.js';
import { installSheetDrawingEditor } from './sheet-drawing-edit.js';
import type { DrawingBox } from './sheet-drawing-edit.js';
import type { SheetValidationRule, SheetValidationCollection } from './sheet-validation.js';
import type { SheetConditionalRule } from './sheet-conditional-format.js';
import { numeric, object, stringValue } from './office-ribbon.js';
import { renderOfficeChart } from './office-chart.js';
import { mountSheetChartViewport } from './sheet-chart-viewport.js';
import { paintWorksheetPicture, paintWorksheetShape } from './sheet-drawing-source.js';
import { renderSheetCamera, type SheetCameraPage } from './sheet-camera.js';
import { paintWorksheetSparkline } from './sheet-sparkline.js';
import { paintSavedSlicer } from './sheet-slicer.js';
import { paintSheetTimeline } from './sheet-timeline.js';
import { indexSheetPivotPresentation, paintSheetPivotCell } from './sheet-pivot-cell.js';
import type { PivotPresentation } from './sheet-pivot-cell.js';
import { sheetDateOrders, type SheetDateOrder } from './sheet-date-entry.js';

type Fields = Record<string, unknown>;
type SavedWorkbookView = { name: string; guid: string; activeSheet: number };
type SavedSheetView = SheetView & { guid: string; selection?: NonNullable<SheetView['selections']>[number] };
type SheetOutlineGroup = { axis:'row'|'column'; first:number; last:number; level:number; summary:number; collapsed:boolean };
type Sheet = { id: string; name: string; kind?: string; maxRow: number; maxColumn: number; layout?: SheetLayout; state?: string;
  spills?: { anchor: string; range: string; blocked: boolean }[];
  outlineGroups?: SheetOutlineGroup[]; backgroundResourceId?: string; usedCell?: Address; tabColorRgb?: string; printSettings?: WorksheetPageBreaks; customViews?: SavedSheetView[]; macroLocale?: string;
  dataValidations?: SheetValidationRule[]; dataValidationCollections?: SheetValidationCollection; pivotPresentation?: PivotPresentation; sparklines?: Fields[];
  view?: SheetView; review?: Fields; drawings?: Fields[]; merges?: SheetMerge[]; autoFilter?: WorksheetAutoFilter;
  manualHiddenRows?: number[]; unattributedHiddenRows?: number[];
  protection?: { sheet?: boolean; formatColumns?: boolean; formatRows?: boolean; sort?: boolean; autoFilter?: boolean }; protectedRanges?: SheetProtectionRanges };
type Address = { row: number; column: number };
type SelectionRange = NonNullable<ReturnType<typeof sheetRange>>;
export type SheetGestureFill = { sheet: string; range: string; source: string; mode: 'repeat' | 'series'; doubleClick?: boolean };
export type SheetRangeTransfer = { sheet: string; source: string; destination: Address; end: Address; copy: boolean };
export type SheetViewAnchor = { sheet: string; active: Address; origin: Address; extent: Address;
  additional: SelectionRange[]; pane?: SheetPaneName };
type GridPreferences = { row: boolean; column: boolean; eye: boolean };
type FormulaEntry = { sheetId: string; cell: string; original: string; writable: boolean };
type FormulaPoint = { sheetId: string; anchor: Address; end: Address };
type FormulaDrag = { pointerId: number; source: string; span: FormulaSpan; point: FormulaPoint };
type DefinedRange = { name: string; scope?: string; sheet?: string; start?: string; end?: string };
type Axis = ReturnType<typeof sheetAxes>['rows'];
type GridItem = { index: number; size: number };
type GridWindow = { rows: GridItem[]; columns: GridItem[]; fixedRows?: boolean; fixedColumns?: boolean };
type CellDifference = { cell: string; kind: 'different' | 'only-here' | 'only-other' };
type GridPane = {
  name: SheetPaneName; rowBand: number; columnBand: number; headingWidth: number; headingHeight: number;
  frame: HTMLElement; scaled: HTMLElement; zoomTools?: HTMLElement; scroller: HTMLElement; surface: HTMLElement; rowHeads: HTMLElement; columnHeads: HTMLElement;
  drawingLayer: HTMLElement; cancelChartPreview?: () => void; tables: HTMLTableElement[]; mergedTables: { merge: SheetMerge; table: HTMLTableElement }[];
  overflow: ReturnType<typeof createSheetOverflow>; pageBoundaries?: ReturnType<typeof mountWorksheetPageBoundaries>; lastX: number; lastY: number;
};
type PaneStart = ReturnType<typeof sheetSplitPanes>['panes'][number];
export type SheetTrace = {
  kind: 'precedents' | 'dependents'; sheetId: string; top: number; bottom: number; left: number; right: number;
};
type SheetOptions = {
  referenceMode?: 'A1' | 'R1C1';
  sheets: Sheet[];
  definedNames: readonly DefinedRange[];
  customViews: readonly SavedWorkbookView[];
  initial: number;
  statusTools: HTMLElement;
  numberFormat?: (anchor: HTMLElement, selection: SheetSelection) => void;
  companion?: (kind: 'new' | 'compare') => void;
  compareTo?: (sheet: string) => string | undefined;
  copyNative?: () => Promise<void>;
  cutNative?: () => Promise<void>;
  cellMenu?: (anchor: Anchor, cell: HTMLElement, selection: SheetSelection) => void;
  quickFormat?: (selection: SheetSelection) => HTMLElement | undefined;
  clearCells?: (selection: SheetSelection) => Promise<void>;
  transfer?: (edit: SheetRangeTransfer) => Promise<void>;
  painter?: { active(): boolean; cancel(): void; apply(selection: SheetSelection): Promise<void> };
  pasteNative?: () => Promise<void>;
  fill?: (edit: SheetGestureFill) => Promise<void>;
  select: (index: number) => void;
  storage: string;
  editable: boolean;
  revision: number;
  signal: AbortSignal;
  read: (args: Fields, signal: AbortSignal) => Promise<Fields>;
  commit: (sheet: string, cell: string, text: string, dateOrder?: SheetDateOrder) => Promise<void>;
  commitValue: (sheet: string, cell: string, value: unknown) => Promise<void>;
  selected: (selection?: SheetSelection) => void;
  picture: (resource: string) => HTMLElement;
  pictureUrl: (resource: string) => Promise<string>;
  drawing: (drawing?: Fields) => void;
  retainDrawing?: { sheet: string; id: string };
  traces?: readonly SheetTrace[];
  sheetTools?: (anchor: HTMLElement, sheet?: Sheet) => void;
  tabCommands?: Parameters<typeof worksheetTabInteractions>[3];
  axisCommand?: SheetAxisCommand;
  downloadAttachment?: (sheetId:string,drawingId:string)=>Promise<void>;
  openLocalLink?: (path: string) => Promise<void>;
  openAnnotation?: (anchor: HTMLElement, sheetId: string, cell: string) => void;
};
let readerSequence = 0;
const rowHeadingWidth = 54;
const titleHeight = 22;
const address = ({ row, column }: Address) => sheetColumn(column) + row;

function createGridPane(app: Workbench, start: PaneStart): GridPane {
  const frame = element('div', 'worksheet-pane');
  frame.dataset.pane = start.name;
  const scaled = element('div','worksheet-scaled-pane');
  const scroller = element('div', 'worksheet-scroll');
  const surface = element('div', 'worksheet-surface');
  const rowHeads = element('div', 'worksheet-row-heads');
  const columnHeads = element('div', 'worksheet-column-heads');
  const headingWidth = start.columnBand ? 0 : rowHeadingWidth;
  const headingHeight = start.rowBand ? 0 : titleHeight;
  const corner = element('div', 'worksheet-corner');
  rowHeads.hidden = !headingWidth;
  columnHeads.hidden = !headingHeight;
  corner.hidden = !headingWidth || !headingHeight;
  scroller.tabIndex = 0;
  scroller.setAttribute('role', 'region');
  scroller.setAttribute('aria-label', app.tr('worksheet'));
  scroller.append(surface);
  scaled.append(scroller,columnHeads,rowHeads,corner);
  frame.append(scaled);
  return { ...start, frame, scaled, scroller, surface, rowHeads, columnHeads, headingWidth, headingHeight,
    drawingLayer: element('div', 'worksheet-drawings'), tables: [], mergedTables: [], overflow: [], lastX: 0, lastY: 0 };
}

function axisItems(axis: Axis, left: number, right: number): GridItem[] {
  if (!axis.total) return [];
  const items: GridItem[] = [];
  for (let cursor = Math.min(left, Math.max(0, axis.total - 0.001)); cursor < right && cursor < axis.total;) {
    const index = axis.at(cursor);
    const end = axis.offset(index + 1);
    if (end <= cursor) break;
    items.push({ index, size: axis.size(index) });
    cursor = end;
  }
  return items;
}

export function mountSheetView(app: Workbench, root: HTMLElement, toolbar: HTMLElement, options: SheetOptions) {
  const label = (zh: string, en: string) => app.language.startsWith('zh') ? zh : en;
  const useR1C1 = options.referenceMode === 'R1C1';
  const columnCaption = (column: number) => useR1C1 ? String(column) : sheetColumn(column);
  const showFormula = (source: string, cell: Address) => useR1C1 ? showR1C1Formula(source,cell) : source;

  function kindLabel(kind?: string): string {
    if (kind === 'chartSheet') return label('图表工作表', 'Chart sheet');
    if (kind === 'dialogSheet') return label('旧式对话表', 'Legacy dialog sheet');
    if (kind === 'macroSheet') return label('旧式宏表', 'Legacy macro sheet');
    return label('工作表', 'Worksheet');
  }
  const readersId = ++readerSequence;
  const grid = element('div', 'worksheet-grid');
  grid.style.setProperty('--worksheet-row-heading-width', rowHeadingWidth + 'px');
  const tabs = element('div', 'worksheet-tabs');
  const formula = element('div', 'worksheet-formula');
  const printTools = element('div', 'worksheet-print-controls');
  const nameBox = input(app.tr('cellAddress'), useR1C1 ? 'R1C1' : 'A1');
  const formulaBar = input(app.tr('formulaBar'));
  const paneHost = element('div', 'worksheet-panes');
  const printViewport = element('div', 'worksheet-print');
  const special = element('div', 'worksheet-special');
  special.hidden = true;
  const wrapper = element('div', 'worksheet');
  const cancel = button(app.language.startsWith('zh') ? '取消输入' : 'Cancel entry', () => finishFormula(false), 'x');
  const confirm = button(app.language.startsWith('zh') ? '确认输入' : 'Commit entry', () => finishFormula(true), 'check');
  const formulaActions = element('div', 'worksheet-formula-actions');
  if (options.editable) formulaActions.append(cancel, confirm);
  const spillOwner = button(label('定位溢出源', 'Go to spill formula'), () => {
    const selected = currentSpill();
    if (selected && current) locate(current.sheet.id, selected.anchor);
  }, 'locate-fixed');
  const spillError = button(label('查看占用溢出区的单元格', 'Show cells blocking the spill'), () => app.act(showSpillBlock),
    'triangle-alert');
  spillOwner.hidden = spillError.hidden = true;
  formulaActions.append(spillOwner, spillError);
  formulaActions.append(element('span', 'sheet-fx', 'ƒx'));
  formula.append(nameBox, formulaActions, formulaBar);
  const assistance = options.editable ? sheetFormulaAssist(formula,formulaBar,options.signal,useR1C1) : undefined;
  let formulaReferences: ReturnType<NonNullable<typeof assistance>['update']> = [];

  formula.classList.toggle('worksheet-formula-editing', options.editable);
  const listLabel = app.language.startsWith('zh') ? '显示候选项' : 'Show validation choices';
  const validationList = button(listLabel, () => openValidationChoices(), 'chevron-down', 'sheet-validation-picker');
  validationList.setAttribute('aria-haspopup', 'menu');
  validationList.addEventListener('pointerdown', event => { event.preventDefault(); event.stopPropagation() });
  const validationPrompt = element('div', 'sheet-validation-prompt');
  validationPrompt.setAttribute('role', 'note');
  validationList.hidden = validationPrompt.hidden = true;
  const fillHandle = element('div','worksheet-fill-handle');
  fillHandle.setAttribute('aria-hidden','true');
  fillHandle.hidden = true;
  const fillOptions = button(label('自动填充选项','Auto Fill Options'),() => {
    const current = fillChoice;
    if (!current || !options.fill) return;
    app.popups.menu(fillOptions, [
      { label:label('复制单元格','Copy cells'),icon:'copy',checked:current.mode === 'repeat',
        run:() => { if (current.mode !== 'repeat') app.act(() => options.fill!({ ...current,mode:'repeat' })) } },
      { label:label('填充序列','Fill series'),icon:'list-ordered',checked:current.mode === 'series',
        run:() => { if (current.mode !== 'series') app.act(() => options.fill!({ ...current,mode:'series' })) } },
    ]);
  }, 'chevron-down','worksheet-fill-options');
  fillOptions.hidden = true;
  fillOptions.addEventListener('pointerdown',event => event.stopPropagation());
  const spokenSelection = element('span', 'worksheet-accessible-headings');
  spokenSelection.setAttribute('role', 'status');
  spokenSelection.setAttribute('aria-atomic', 'true');
  grid.append(paneHost, validationList, validationPrompt, fillHandle, fillOptions, spokenSelection);
  const changeAxis = options.axisCommand;
  const resizeGrip = changeAxis && sheetDimensionDrag(grid, options.signal, command => app.act(() => changeAxis(command())));
  tabs.setAttribute('role', 'tablist');
  tabs.setAttribute('aria-label', app.tr('worksheet'));
  wrapper.append(formula, grid, printViewport, special, tabs);
  root.append(wrapper);

  const available = options.sheets.map((sheet, index) => ({ sheet, index }))
    .filter(({ sheet }) => sheet.state !== 'hidden' && sheet.state !== 'veryHidden');
  let current = available.find(item => item.index === options.initial) ?? available[0];
  let pivotPresentation = indexSheetPivotPresentation(current?.sheet.pivotPresentation);
  let sparklines = new Map((current?.sheet.sparklines ?? []).map(item => [stringValue(item.targetCell), item]));
  let customViewGuid = '';
  const effectiveView = (): SheetView | undefined => {
    const normal = current?.sheet.view;
    const saved = current?.sheet.customViews?.find(view => view.guid.toUpperCase() === customViewGuid);
    return saved ? { ...normal, ...saved, pane:saved.pane, topLeftCell:saved.topLeftCell,
      selections: saved.selection ? [saved.selection] : [] } : normal;
  };
  let anchoredMerges = new Map<string, SheetMerge>();
  let traces = options.traces ?? [];
  let axes = sheetAxes(current?.sheet.layout);
  let filterRange = sheetRange(current?.sheet.autoFilter?.reference ?? '');
  let active: Address = { row: 1, column: 1 };
  let origin = active;
  let extent = active;
  let supplemental: SelectionRange[] = [];
  let selectedRanges: string[] = [];
  let latestSelection: SheetSelection | undefined;
  let spillBlock: { sheet: string; source: string; cells: Set<string> } | undefined;
  let headerSerial = 0;
  let summaryKey = '';
  let summaryTimer: ReturnType<typeof setTimeout> | undefined;
  let summaryRequest: AbortController | undefined;
  let drag: number | undefined;
  let axisDrag: { pointer: number; kind: 'row'|'column'; index: number } | undefined;
  let rangeDrag: { pointer: number; x: number; y: number; source: SelectionRange; grabbed: Address;
    destination?: Address; end?: Address } | undefined;
  let closeQuickFormat: (() => void) | undefined;
  let latestFormatKey: string | undefined;
  let drawnSelection: { node: HTMLElement; editor?: ReturnType<typeof installSheetDrawingEditor> } | undefined;
  const drawingActivators = new Map<HTMLElement,() => void>();
  let fillChoice: SheetGestureFill | undefined;
  let fillClick: { sheet: string; source: string; time: number } | undefined;
  let fillDrag: { pointer: number; x: number; y: number; from: Address; to: Address; target: Address } | undefined;
  let lastSelection = '';
  let lastWindow = '';
  let windowRequest: AbortController | undefined;
  let printRequest: AbortController | undefined;
  let frame = 0;
  let panes: GridPane[] = [];
  let activePane: GridPane | undefined;
  let initialPanePositions: ReadonlyMap<GridPane, { x: number; y: number }> | undefined;
  let edit: HTMLInputElement | undefined;
  let entry: FormulaEntry | undefined;
  let point: FormulaPoint | undefined;
  let formulaDrag: FormulaDrag | undefined;
  let writing = false;
  let reviewMarks = new Map<string, 'note' | 'thread'>();
  let conditionalPreview: { sheetId: string; id: string; ranges: NonNullable<ReturnType<typeof sheetRange>>[] } | undefined;
  let dismissedPrompt: string | undefined;
  let validationSelection: string | undefined;
  let print = localStorage.getItem(options.storage + ':view') === 'print';
  let printReference: string | undefined;
  const pageBreakKey = options.storage + ':page-breaks';
  let showPageBreaks = localStorage.getItem(pageBreakKey) === 'true';
  const cells = new Map<string, Cell>();
  const differences = new Map<string, CellDifference['kind']>();
  const gridButton = button(app.tr('gridView'), () => setPrint(false), 'table-2');
  const printButton = button(app.tr('printPreview'), () => setPrint(true), 'printer');
  const breaksButton = button(label('分页线', 'Page break lines'), () => {
    showPageBreaks = !showPageBreaks;
    localStorage.setItem(pageBreakKey, String(showPageBreaks));
    if (print) setPrint(false);
    breaksButton.setAttribute('aria-pressed', String(showPageBreaks));
    lastWindow = '';
    schedule();
  }, 'separator-horizontal');
  breaksButton.setAttribute('aria-pressed', String(showPageBreaks));
  const views = element('div', 'page-controls');
  views.classList.add('worksheet-grid-controls');
  views.append(gridButton, printButton);
  if (options.editable) options.statusTools.append(breaksButton);
  else views.append(breaksButton);
  if (options.companion) {
    const splitView = button(label('工作簿视图', 'Workbook views'), event => app.popups.menu(event.currentTarget as HTMLElement, [
      { label: label('打开另一视图','Open another view'), icon: 'panel-right', run: () => options.companion?.('new') },
      { label: label('并排比较工作表','Compare sheets side by side'), icon: 'columns-2',
        disabled: available.length < 2, run: () => options.companion?.('compare') },
    ]), 'panels-top-left','worksheet-companion-menu');
    splitView.setAttribute('aria-haspopup','menu');
    views.append(splitView);
  }
  toolbar.append(views);
  if (options.customViews.length) {
    const selector = element('select', 'worksheet-custom-views');
    selector.setAttribute('aria-label', label('自定义视图', 'Custom views'));
    selector.append(new Option(label('默认视图', 'Default view'), ''),
      ...options.customViews.map(view => new Option(view.name, view.guid.toUpperCase())));
    selector.addEventListener('change', () => {
      if (current && !print) rememberGrid();
      customViewGuid = selector.value;
      const view = options.customViews.find(item => item.guid.toUpperCase() === customViewGuid);
      if (view) current = available.find(item => item.index === view.activeSheet)
        ?? available.find(item => item.sheet.customViews?.some(saved => saved.guid === view.guid)) ?? current;
      refresh();
    });
    toolbar.append(selector);
  }
  const summary = element('div', 'worksheet-summary');
  summary.setAttribute('role', 'status');
  summary.hidden = true;
  options.statusTools.append(summary);
  const zoomHost = options.editable ? options.statusTools : toolbar;
  let singleScale = 1;
  const gridZoom = mountZoomControls(app, zoomHost, options.storage + ':grid-zoom', scale => {
    singleScale = scale;
    if (panes.length < 2) grid.style.zoom = String(scale);
    schedule();
  });
  const descriptions = {
    topLeft: label('左上窗格缩放','Zoom in upper-left pane'), topRight: label('右上窗格缩放','Zoom in upper-right pane'),
    bottomLeft: label('左下窗格缩放','Zoom in lower-left pane'), bottomRight: label('右下窗格缩放','Zoom in lower-right pane'),
  };
  function showZoom(): void {
    gridZoom.hidden = grid.hidden || panes.length > 1;
    for (const pane of panes) if (pane.zoomTools) pane.zoomTools.hidden = grid.hidden || pane !== activePane;
  }
  const preferenceKey = options.storage + ':grid-display';
  let prefs: GridPreferences = { row: false, column: false, eye: false };
  try { prefs = { ...prefs, ...JSON.parse(localStorage.getItem(preferenceKey) ?? '{}') } } catch { /* Use standard colors and grid. */ }
  const displayModes = { row: label('突出当前行', 'Highlight active row'), column: label('突出当前列', 'Highlight active column'),
    eye: label('护眼配色', 'Eye comfort colors') };
  function applyColors(): void {
    grid.toggleAttribute('data-highlight-row', prefs.row === true);
    grid.toggleAttribute('data-highlight-column', prefs.column === true);
    grid.toggleAttribute('data-eye-comfort', prefs.eye === true);
  }
  applyColors();
  const display = button(label('网格显示和复制', 'Grid display and copy'), event => {
    app.popups.menu(event.currentTarget as HTMLElement, [
      ...Object.entries(displayModes).map(([id, caption]) => {
        const key = id as keyof GridPreferences;
        return { label: caption, icon: prefs[key] ? 'check' : undefined, run: () => {
          prefs[key] = !prefs[key];
          localStorage.setItem(preferenceKey, JSON.stringify(prefs));
          applyColors();
        } };
      }),
      { label: label('复制可见单元格', 'Copy visible cells'), icon: 'copy', disabled: selectedRanges.length !== 1, run: () => copySelection(false) },
      { label: label('复制并包含隐藏行列', 'Copy including hidden rows and columns'), icon: 'copy',
        disabled: selectedRanges.length !== 1, run: () => copySelection(true) },
    ]);
  }, 'sliders-horizontal', 'worksheet-display');
  display.setAttribute('aria-haspopup', 'menu');
  const fullScreen = button(label('全屏网格', 'Full-screen grid'), () => app.act(() => grid.requestFullscreen()), 'maximize', 'worksheet-fullscreen');
  const exitFullScreen = button(label('退出全屏网格', 'Exit full-screen grid'),
    () => app.act(() => document.exitFullscreen()), 'minimize', 'worksheet-exit-fullscreen');
  grid.append(exitFullScreen);
  views.append(display, fullScreen);
  const dateSetting = options.storage + ':date-input';
  const savedOrder = localStorage.getItem(dateSetting);
  let dateOrder = sheetDateOrders.find(option => option === savedOrder);
  if (options.editable) {
    const modes = {
      'year-month-day': label('年 / 月 / 日','Year / month / day'),
      'month-day-year': label('月 / 日 / 年','Month / day / year'),
      'day-month-year': label('日 / 月 / 年','Day / month / year'),
    };
    const dates = button(label('日期录入格式','Date entry order'), event => app.popups.menu(event.currentTarget as HTMLElement, [
      { label: label('按原样录入','Enter as typed'), icon: dateOrder ? undefined : 'check', run: () => {
        dateOrder = undefined;
        localStorage.removeItem(dateSetting);
      } },
      ...sheetDateOrders.map(order => ({ label: modes[order], icon: dateOrder === order ? 'check' : undefined, run: () => {
        dateOrder = order;
        localStorage.setItem(dateSetting,order);
      } })),
    ]),'calendar-days','worksheet-date-entry');
    dates.setAttribute('aria-haspopup','menu');
    views.append(dates);
  }
  toolbar.append(printTools);

  const tabButtons = available.map(({ sheet, index }) => {
    const icon = sheet.kind === 'chartSheet' ? 'chart-column' : sheet.kind === 'dialogSheet' ? 'panel-top' : sheet.kind === 'macroSheet' ? 'file-code' : undefined;
    const control = button(sheet.name, () => changeSheet(index), icon, 'worksheet-tab');
    control.setAttribute('role', 'tab');
    control.dataset.sheetKind = sheet.kind ?? 'worksheet';
    if (icon) control.setAttribute('aria-description', kindLabel(sheet.kind));
    if (/^[0-9a-f]{8}$/iu.test(sheet.tabColorRgb ?? '')) control.style.setProperty('--sheet-tab-color', '#' + sheet.tabColorRgb!.slice(2));
    control.addEventListener('pointerdown', event => {
      if (entry && formulaBar.value.startsWith('=')) event.preventDefault();
    });
    if (options.sheetTools) control.addEventListener('contextmenu', event => {
      event.preventDefault();
      options.sheetTools?.(control, sheet);
    });
    control.addEventListener('keydown', event => {
      const currentTab = available.findIndex(item => item.index === current?.index);
      const adjacent = currentTab + (event.key === 'ArrowLeft' ? -1 : event.key === 'ArrowRight' ? 1 : 0);
      if (adjacent === currentTab || !available[adjacent]) return;
      event.preventDefault();
      changeSheet(available[adjacent]!.index);
      tabButtons[adjacent]?.focus();
    });
    tabs.append(control);
    return control;
  });
  if (options.sheetTools) tabs.append(button(app.language.startsWith('zh') ? '新建工作表' : 'New sheet',
    event => options.sheetTools?.(event.currentTarget as HTMLElement), 'plus', 'worksheet-new-tab'));
  if (options.tabCommands) worksheetTabInteractions(app, tabs, available.map(({sheet,index}, i) => ({
    control:tabButtons[i]!, id:sheet.id, name:sheet.name, index,
  })), options.tabCommands, options.signal);
  const sheetStorage = () => options.storage + ':' + current?.sheet.id + (customViewGuid ? ':' + customViewGuid : '');
  const rtl = () => effectiveView()?.rightToLeft === true;
  const scrollX = (pane: GridPane) => Math.abs(pane.scroller.scrollLeft);
  const moveX = (pane: GridPane, offset: number) => { pane.scroller.scrollLeft = (rtl() ? -1 : 1) * Math.max(0, offset) };
  const paneAt = (node: EventTarget | null) => node instanceof Node && panes.find(pane => pane.scroller.contains(node)) || undefined;
  function movePane(pane: GridPane, x: number, y: number): void {
    if (scrollX(pane) !== x) moveX(pane, x);
    if (pane.scroller.scrollTop !== y) pane.scroller.scrollTop = y;
    const currentX = scrollX(pane);
    const currentY = pane.scroller.scrollTop;
    const changedX = currentX !== pane.lastX;
    const changedY = currentY !== pane.lastY;
    pane.lastX = currentX;
    pane.lastY = currentY;
    // Only send the changed axis. Scroll events from a synchronized pane may arrive after another gesture.
    for (const neighbor of panes) {
      if (neighbor === pane) continue;
      if (changedX && neighbor.columnBand === pane.columnBand) {
        moveX(neighbor, currentX);
        neighbor.lastX = scrollX(neighbor);
      }
      if (changedY && neighbor.rowBand === pane.rowBand) {
        neighbor.scroller.scrollTop = currentY;
        neighbor.lastY = neighbor.scroller.scrollTop;
      }
    }
  }

  function mergeAt({ row, column }: Address): SheetMerge | undefined {
    return current?.sheet.merges?.find(merge => intersectsSheetMerge(merge, row, column, row, column));
  }
  function anchorOf(target: Address): Address {
    const merge = mergeAt(target);
    return merge ? { row: merge.startRow, column: merge.startColumn } : target;
  }
  function writable() {
    const spill = currentSpill();
    return options.editable && (!spill || spill.anchor === address(active)) && sheetCellWritable(current?.sheet.protection?.sheet === true, current?.sheet.protectedRanges ?? [],
      active.row, active.column, cells.get(address(active))?.style?.locked !== false);
  }
  function currentSpill() {
    const spills = current?.sheet.spills;
    const reference = address(active);
    return spills?.find(item => item.anchor === reference) ?? spills?.find(item => {
      if (item.blocked) return false;
      const bounds = sheetRange(item.range);
      return bounds && active.row >= bounds.start.row && active.row <= bounds.end.row
        && active.column >= bounds.start.column && active.column <= bounds.end.column;
    });
  }
  function markSpillBlockers() {
    for (const td of grid.querySelectorAll<HTMLElement>('td[data-cell]')) {
      td.toggleAttribute('data-spill-blocker', Boolean(spillBlock?.cells.has(td.dataset.cell ?? '')));
    }
  }
  async function showSpillBlock() {
    const sheet = current?.sheet.id;
    const source = currentSpill()?.anchor;
    if (!sheet || !source) return;
    const result = await options.read({ view: 'spillBlockers', sheet, anchor: source }, options.signal);
    if (current?.sheet.id !== sheet || address(active) !== source) return;
    const cells = Array.isArray(result.cells) ? result.cells.filter(value => typeof value === 'string') : [];
    spillBlock = { sheet, source, cells: new Set(cells) };
    markSpillBlockers();
  }
  function markFormulaReference(node: HTMLTableCellElement): void {
    const row = Number(node.dataset.row), column = Number(node.dataset.column);
    const mark = formulaReferences.find(({area:{start,end}})=>row>=start.row && row<=end.row && column>=start.column && column<=end.column);
    if (!mark) { delete node.dataset.sheetReferenceColor; node.style.removeProperty('--sheet-reference-widths'); return }
    const {start,end} = mark.area;
    node.dataset.sheetReferenceColor = String(mark.index);
    node.style.setProperty('--sheet-reference-widths',[row===start.row,column===end.column,row===end.row,column===start.column]
      .map(edge=>edge?'1px':'0').join(' '));
  }
  function refreshFormulaAssistance(): void {
    const next = assistance?.update(!formulaBar.readOnly,current?.sheet.name,entry ? sheetAddress(entry.cell) ?? active : active) ?? [];
    if (next === formulaReferences) return;
    formulaReferences = next;
    for (const pane of panes) {
      for (const cell of pane.surface.querySelectorAll<HTMLTableCellElement>('td[data-cell]')) markFormulaReference(cell);
    }
  }
  function updateFormula(): void {
    const id = address(active);
    const spill = currentSpill();
    spillOwner.hidden = !spill || spill.anchor === id;
    spillError.hidden = !spill?.blocked || spill.anchor !== id;
    if (spillBlock && (spillBlock.source !== id || spillBlock.sheet !== current?.sheet.id)) spillBlock = undefined;
    const from = { row: Math.min(origin.row, extent.row), column: Math.min(origin.column, extent.column) };
    const to = { row: Math.max(origin.row, extent.row), column: Math.max(origin.column, extent.column) };
    const range = formatRange(from, to);
    const rectangles = [...supplemental, { start: from, end: to }];
    selectedRanges = [...new Set(rectangles.map(({ start, end }) => formatRange(start, end)))];
    if (document.activeElement !== nameBox) nameBox.value = useR1C1 ? rectangles.map(({start,end})=>{
      const first = r1c1Address(start), last = r1c1Address(end);
      return first===last ? first : first+':'+last;
    }).join(',') : selectedRanges.join(',');
    const cell = cells.get(id);
    if (!entry && document.activeElement !== formulaBar) {
      formulaBar.value = showFormula(cell?.formulaBarValue ?? scalar(cell?.value),active);
    }
    formulaBar.readOnly = !(entry?.writable ?? writable());
    formulaBar.title = formulaBar.readOnly && options.editable
      ? spill && spill.anchor !== id ? label('此格由溢出公式 ' + spill.anchor + ' 生成', 'Result of spill formula ' + spill.anchor)
        : label('工作表受保护，当前格不可编辑', 'This cell is locked by worksheet protection') : '';
    confirm.disabled = formulaBar.readOnly;
    refreshFormulaAssistance();
    showZoom();
    for (const pane of panes) {
      pane.frame.toggleAttribute('data-active-pane', pane === activePane);
      for (const heading of pane.rowHeads.children) {
        heading.toggleAttribute('data-active-heading', Number((heading as HTMLElement).dataset.index) === active.row);
      }
      for (const heading of pane.columnHeads.children) {
        heading.toggleAttribute('data-active-heading', Number((heading as HTMLElement).dataset.index) === active.column);
      }
    }
    for (const pane of panes) for (const node of pane.surface.querySelectorAll<HTMLTableCellElement>('td[data-cell]')) {
      const row = Number(node.dataset.row);
      const column = Number(node.dataset.column);
      const merge = anchoredMerges.get(node.dataset.cell ?? '');
      const topEdge = row === from.row, bottomEdge = (merge?.endRow ?? row) === to.row;
      const firstEdge = column === from.column, lastEdge = (merge?.endColumn ?? column) === to.column;
      const selected = rectangles.some(({ start, end }) => merge ? intersectsSheetMerge(merge, start.row, start.column, end.row, end.column)
        : row >= start.row && row <= end.row && column >= start.column && column <= end.column);
      node.toggleAttribute('data-spill-blocker', Boolean(spillBlock?.cells.has(node.dataset.cell ?? '')));
      node.toggleAttribute('data-active-row', row === active.row);
      node.toggleAttribute('data-active-column', column === active.column);
      if (selected) node.setAttribute('aria-selected', 'true');
      else node.removeAttribute('aria-selected');
      if (options.transfer && !supplemental.length && selected && (topEdge || bottomEdge || firstEdge || lastEdge)) {
        node.dataset.rangeEdges = [topEdge && 'top',bottomEdge && 'bottom',firstEdge && 'first',lastEdge && 'last'].filter(Boolean).join(' ');
      } else delete node.dataset.rangeEdges;
      node.classList.toggle('worksheet-active-cell', node.dataset.cell === id && pane === activePane);
      node.toggleAttribute('data-formula-point', Boolean(point && point.sheetId === current?.sheet.id
        && row >= Math.min(point.anchor.row, point.end.row) && row <= Math.max(point.anchor.row, point.end.row)
        && column >= Math.min(point.anchor.column, point.end.column) && column <= Math.max(point.anchor.column, point.end.column)));
    }
    if (!current) return;
    if (document.activeElement === activePane?.scroller) {
      const spokenAddress = useR1C1 ? r1c1Address(active) : id;
      const value = scalar(cell?.value) || label('空白', 'Blank');
      const report = current.sheet.name + ' · ' + spokenAddress + ' · ' + value;
      if (spokenSelection.textContent !== report) spokenSelection.textContent = report;
    }
    updateValidation(id);
    positionFillHandle(to);
    const selection: SheetSelection = { sheet: current.sheet.id, cell: id, range, row: active.row, column: active.column,
      endRow: to.row, endColumn: to.column, value: cell?.formulaBarValue ?? scalar(cell?.value), style: cell?.style, ranges: selectedRanges };
    latestSelection = selection;
    summarize(selection.sheet, selectedRanges);
    if (closeQuickFormat && (latestFormatKey !== selection.sheet + '!' + selection.range || edit || entry)) closeQuickFormat();
    const key = JSON.stringify(selection);
    if (key !== lastSelection) { lastSelection = key; options.selected(selection) }
  }
  function positionFillHandle(end: Address): void {
    fillHandle.hidden = fillOptions.hidden = true;
    if (!options.fill || print || edit || !activePane || selectedRanges.length !== 1 || !writable()) return;
    const td = activePane.surface.querySelector<HTMLElement>('td[data-cell="' + address(end) + '"]');
    if (!td) return;
    const cell = td.getBoundingClientRect();
    const viewport = activePane.scroller.getBoundingClientRect();
    if (cell.right > viewport.right || cell.bottom > viewport.bottom || cell.right < viewport.left + activePane.headingWidth
      || cell.bottom < viewport.top + activePane.headingHeight) return;
    const root = grid.getBoundingClientRect();
    const scale = root.width / Math.max(1,grid.clientWidth);
    fillHandle.style.left = (cell.right-root.left)/scale-5+'px';
    fillHandle.style.top = (cell.bottom-root.top)/scale-5+'px';
    fillHandle.hidden = false;
    if (fillChoice?.sheet === current?.sheet.id && fillChoice?.range === selectedRanges[0]) {
      fillOptions.style.left = Math.min(grid.clientWidth-26,Math.max(1,(cell.right-root.left)/scale+6))+'px';
      fillOptions.style.top = Math.min(grid.clientHeight-26,Math.max(1,(cell.bottom-root.top)/scale+6))+'px';
      fillOptions.hidden = false;
    }
  }
  function paintFillArea(target?: { from: Address; to: Address }): void {
    for (const node of grid.querySelectorAll<HTMLElement>('td[data-cell]')) {
      const row = Number(node.dataset.row), column = Number(node.dataset.column);
      node.toggleAttribute('data-fill-preview',Boolean(target && row>=target.from.row && row<=target.to.row
        && column>=target.from.column && column<=target.to.column));
    }
  }
  function fillBounds(drag: NonNullable<typeof fillDrag>) {
    const {from,to,target} = drag;
    return {from:{row:Math.min(from.row,target.row),column:Math.min(from.column,target.column)},
      to:{row:Math.max(to.row,target.row),column:Math.max(to.column,target.column)}};
  }
  fillHandle.addEventListener('pointerdown',event=>{
    if (event.button!==0 || !options.fill) return;
    const source = sheetRange(selectedRanges[0] ?? '');
    if (!source) return;
    event.preventDefault();
    event.stopPropagation();
    grid.setPointerCapture(event.pointerId);
    fillDrag={pointer:event.pointerId,x:event.clientX,y:event.clientY,from:source.start,to:source.end,target:source.end};
  });
  function updateFillTarget(event: PointerEvent): void {
    if (fillDrag?.pointer!==event.pointerId) return;
    const td = document.elementFromPoint(event.clientX,event.clientY)?.closest<HTMLElement>('td[data-cell]');
    if (!td || !grid.contains(td)) return;
    const hit = { row:Number(td.dataset.row),column:Number(td.dataset.column) };
    const {from,to} = fillDrag;
    const overshootRows = Math.max(0,from.row-hit.row,hit.row-to.row);
    const overshootColumns = Math.max(0,from.column-hit.column,hit.column-to.column);
    fillDrag.target = overshootRows >= overshootColumns ? { row:hit.row,column:to.column } : { row:to.row,column:hit.column };
    paintFillArea(fillBounds(fillDrag));
  }
  grid.addEventListener('pointermove', updateFillTarget, {signal:options.signal});
  const finishFill = (event: PointerEvent, accept: boolean) => {
    const drag = fillDrag;
    if (!drag || event.pointerId!==drag.pointer) return;
    if (accept && Math.hypot(event.clientX-drag.x,event.clientY-drag.y) > 3) updateFillTarget(event);
    fillDrag=undefined;
    paintFillArea();
    if (!accept || !options.fill || !current) return;
    const bounds = fillBounds(drag);
    const range = formatRange(bounds.from,bounds.to);
    const source = formatRange(drag.from,drag.to);
    const sheet = current.sheet.id;
    const mode = event.ctrlKey || event.metaKey ? 'repeat' : 'series';
    if (range !== source) {
      fillClick = undefined;
      app.act(() => options.fill!({sheet,range,source,mode}));
    } else if (fillClick?.sheet === sheet && fillClick.source === source && event.timeStamp-fillClick.time < 500) {
      fillClick = undefined;
      app.act(() => options.fill!({sheet,range,source,mode,doubleClick:true}));
    } else fillClick = {sheet,source,time:event.timeStamp};
  };
  grid.addEventListener('pointerup',event=>finishFill(event,true),{signal:options.signal});
  grid.addEventListener('pointercancel',event=>finishFill(event,false),{signal:options.signal});
  function copySelection(includeHidden: boolean): void {
    if (!current || selectedRanges.length !== 1 || print) return;
    const fields = { view: 'selection-copy', sheet: current.sheet.id, ranges: selectedRanges, includeHidden };
    app.act(async () => {
      const result = await options.read(fields, options.signal);
      if (typeof result.text === 'string' && !options.signal.aborted) await navigator.clipboard.writeText(result.text);
    });
  }
  function summarize(sheet?: string, ranges?: string[]): void {
    const key = sheet && ranges ? sheet + '!' + ranges.join(',') : '';
    if (key === summaryKey) return;
    summaryKey = key;
    summary.hidden = true;
    clearTimeout(summaryTimer);
    summaryRequest?.abort();
    if (!sheet || !ranges) return;
    summaryTimer = setTimeout(() => {
      const controller = new AbortController();
      summaryRequest = controller;
      void options.read({ view: 'selection-summary', sheet, ranges }, controller.signal).then(result => {
        if (controller.signal.aborted || options.signal.aborted || key !== summaryKey) return;
        const count = numeric(result.count);
        if (!count) return;
        const format = new Intl.NumberFormat(app.language, { maximumSignificantDigits: 14 });
        const metrics = [
          ['count', label('计数', 'Count'), count], ['sum', label('求和', 'Sum'), result.sum],
          ['average', label('平均值', 'Average'), result.average],
        ] as const;
        summary.replaceChildren(...metrics.flatMap(([metric, caption, value]) => {
          if (typeof value !== 'number') return [];
          const item = element('span', '', caption + ' ' + format.format(value));
          item.dataset.summary = metric;
          item.dataset.value = String(value);
          return [item];
        }));
        summary.hidden = false;
      }).catch(error => { if (!controller.signal.aborted) console.warn('Spreadsheet selection summary failed', error) });
    }, 90);
  }
  function rulesAt(id: string): SheetValidationRule[] {
    const value = sheetAddress(id);
    if (!value) return [];
    return (current?.sheet.dataValidations ?? []).filter(rule => rule.ranges.some(reference => {
      const range = sheetRange(reference);
      return range && value.row >= range.start.row && value.row <= range.end.row
        && value.column >= range.start.column && value.column <= range.end.column;
    }));
  }
  function updateValidation(id: string): void {
    validationList.hidden = validationPrompt.hidden = true;
    if (!writable() || print || edit || !current) return;
    const key = current.sheet.id + '!' + id;
    if (key !== validationSelection) {
      dismissedPrompt = undefined;
      validationSelection = key;
    }
    const selected = activePane?.surface.querySelector<HTMLElement>('td[data-cell="' + id + '"]');
    if (!selected || !activePane) return;
    const rect = selected.getBoundingClientRect();
    const viewport = activePane.scroller.getBoundingClientRect();
    if (!rect.width || !rect.height || rect.right <= viewport.left || rect.left >= viewport.right
      || rect.bottom <= viewport.top || rect.top >= viewport.bottom) return;
    const rules = rulesAt(id);
    const gridRect = grid.getBoundingClientRect();
    const scale = gridRect.width / grid.offsetWidth || 1;
    const left = Math.max(0, (rect.left - gridRect.left) / scale);
    const top = Math.max(0, (rect.top - gridRect.top) / scale);
    const bottom = (rect.bottom - gridRect.top) / scale;
    if (rules.some(rule => rule.type === 'list' && !rule.showDropDown)) {
      validationList.hidden = false;
      validationList.style.left = Math.min(grid.clientWidth - 19, rtl() ? left : (rect.right - gridRect.left) / scale - 18) + 'px';
      validationList.style.top = top + 'px';
      validationList.style.height = Math.min(22, rect.height / scale) + 'px';
    }
    const prompt = rules.find(rule => rule.showInputMessage && (rule.promptTitle || rule.prompt)
      && !current?.sheet.dataValidationCollections?.[rule.source]?.disablePrompts);
    if (!prompt || dismissedPrompt === key) return;
    validationPrompt.replaceChildren(...(prompt.promptTitle ? [element('strong', '', prompt.promptTitle)] : []),
      ...(prompt.prompt ? [element('p', '', prompt.prompt)] : []));
    validationPrompt.dataset.cell = id;
    validationPrompt.hidden = false;
    validationPrompt.style.left = Math.min(left, Math.max(0, grid.clientWidth - validationPrompt.offsetWidth)) + 'px';
    validationPrompt.style.top = (bottom + validationPrompt.offsetHeight < grid.clientHeight ? bottom + 2
      : Math.max(0, top - validationPrompt.offsetHeight - 2)) + 'px';
  }
  function openValidationChoices(): void {
    const target = currentEntry();
    if (!target || validationList.hidden || writing) return;
    const size = 35;
    const page = (offset: number) => app.act(async () => {
      const result = await options.read({ view: 'validationOptions', sheet: target.sheetId, cell: target.cell, offset, count: size }, options.signal);
      const latest = currentEntry();
      if (latest?.sheetId !== target.sheetId || latest.cell !== target.cell || validationList.hidden) return;
      const values: unknown[] = Array.isArray(result.options) ? result.options : [];
      const items = values.map(value => ({ label: scalar(value), icon: undefined as string | undefined, run: () => {
        if (writing) return;
        writing = true;
        app.act(() => options.commitValue(target.sheetId, target.cell, value).finally(() => { writing = false }));
      } }));
      if (offset) items.unshift({ label: app.tr('previousPage'), icon: 'chevron-left', run: () => page(offset - size) });
      if (offset + size < numeric(result.total)) items.push({ label: app.tr('nextPage'), icon: 'chevron-right', run: () => page(offset + size) });
      app.popups.menu(validationList, items.length ? items : [{ label: app.tr('noMatch'), disabled: true, run: () => {} }]);
    });
    page(0);
  }
  const formatRange = (start: Address, end: Address) => address(start) === address(end) ? address(start) : address(start) + ':' + address(end);
  const gridModeKey = () => sheetStorage() + (options.editable ? ':edit-grid' : ':read-grid');
  function rememberGrid(): void {
    if (!activePane) return;
    const offsets = Object.fromEntries(panes.map(pane => [pane.name, { x: scrollX(pane), y: pane.scroller.scrollTop }]));
    const snapshot = JSON.stringify({
      active: address(active), origin: address(origin), extent: address(extent),
      additional: supplemental.map(range => formatRange(range.start, range.end)),
      ...offsets[activePane.name], activePane: activePane.name, offsets,
    });
    localStorage.setItem(gridModeKey(), snapshot);
    localStorage.setItem(sheetStorage() + ':grid', snapshot);
  }
  function restoreGrid(view: ReturnType<typeof sheetSplitPanes>): void {
    const raw = localStorage.getItem(gridModeKey()) ?? localStorage.getItem(sheetStorage() + ':grid');
    let saved: { active?: string; origin?: string; extent?: string; additional?: string[]; x?: number; y?: number;
      activePane?: SheetPaneName; offsets?: Partial<Record<SheetPaneName, { x: number; y: number }>> } = {};
    if (raw) { try { saved = JSON.parse(raw) ?? {} } catch { /* Start at A1. */ } }
    const initialPane = saved.activePane ?? view.activePane.name;
    activePane = panes.find(pane => pane.name === initialPane) ?? panes[0];
    const nativeSelection = effectiveView()?.selections?.find(selection => selection.pane === activePane?.name)?.activeCell;
    active = anchorOf(sheetAddress(saved.active ?? nativeSelection ?? 'A1') ?? { row: 1, column: 1 });
    origin = anchorOf(sheetAddress(saved.origin ?? '') ?? active);
    extent = saved.origin !== (saved.extent ?? saved.active) ? sheetAddress(saved.extent ?? saved.active ?? '') ?? active : active;
    supplemental = (saved.additional ?? []).map(sheetRange).filter(range => range !== undefined);
    const frozen = frozenPanes();
    const frozenStart = sheetAddress(effectiveView()?.pane?.topLeftCell ?? '');
    const positions = new Map<GridPane, { x: number; y: number }>();
    for (const [index, pane] of panes.entries()) {
      const offset = saved.offsets?.[pane.name] ?? (panes.length === 1 ? saved : undefined);
      const start = view.panes[index]!;
      const x = frozen.column ? axes.columns.offset(frozenStart?.column ?? frozen.column + 1) - axes.columns.offset(frozen.column + 1)
        : axes.columns.offset(start.column);
      const y = frozen.row ? axes.rows.offset(frozenStart?.row ?? frozen.row + 1) - axes.rows.offset(frozen.row + 1)
        : axes.rows.offset(start.row);
      positions.set(pane, { x: offset?.x ?? x, y: offset?.y ?? y });
    }
    initialPanePositions = positions;
  }
  function initializePanePositions(): void {
    const positions = initialPanePositions;
    if (!positions || panes.some(pane => !pane.scroller.clientWidth || !pane.scroller.clientHeight)) return;
    initialPanePositions = undefined;
    for (const [pane, { x, y }] of positions) {
      moveX(pane, x);
      pane.scroller.scrollTop = y;
      pane.lastX = scrollX(pane);
      pane.lastY = pane.scroller.scrollTop;
    }
  }
  function choose(target: Address, reveal = false, extend = false, append = false): void {
    initializePanePositions();
    fillChoice = undefined;
    clearDrawingSelection();
    if (append && selectedRanges.length < 64) {
      supplemental = selectedRanges.map(sheetRange).filter(range => range !== undefined);
    } else if (!extend) supplemental = [];
    active = anchorOf(target);
    if (!extend) origin = active;
    extent = extend ? target : active;
    const pane = activePane;
    if (reveal && pane) {
      const left = axes.columns.offset(active.column);
      const top = axes.rows.offset(active.row);
      const right = left + axes.columns.size(active.column);
      const bottom = top + axes.rows.size(active.row);
      const frozen = frozenPanes();
      const pinnedX = axes.columns.offset(frozen.column + 1);
      const pinnedY = axes.rows.offset(frozen.row + 1);
      const x = scrollX(pane);
      const y = pane.scroller.scrollTop;
      const revealX = active.column > frozen.column && (left < x + pinnedX || right + pane.headingWidth > x + pane.scroller.clientWidth);
      const revealY = active.row > frozen.row && (top < y + pinnedY || bottom + pane.headingHeight > y + pane.scroller.clientHeight);
      movePane(pane, revealX ? Math.max(0, left - pinnedX) : x, revealY ? Math.max(0, top - pinnedY) : y);
    }
    updateFormula();
    rememberGrid();
  }
  function selectionAnchor(): SheetViewAnchor | undefined {
    if (!current || print) return;
    return { sheet: current.sheet.id, active, origin, extent, additional: supplemental.slice(), pane: activePane?.name };
  }
  function restoreSelection(source: SheetViewAnchor): void {
    const target = available.find(item => item.sheet.id === source.sheet);
    if (!target) return;
    if (print) setPrint(false);
    changeSheet(target.index);
    activePane = panes.find(item => item.name === source.pane) ?? activePane;
    choose(source.active, true);
    origin = source.origin;
    extent = source.extent;
    supplemental = source.additional.slice();
    updateFormula();
    rememberGrid();
  }
  function selectGridAxis(axis: 'row' | 'column', index: number, extend = false, append = false): void {
    const anchor = extend ? origin[axis] : index;
    const col = axis === 'column' ? index : active.column;
    const row = axis === 'row' ? index : active.row;
    choose({ row, column: col }, false, false, append);
    origin = axis === 'row' ? { row: anchor, column: 1 } : { row: 1, column: anchor };
    extent = axis === 'row' ? { row: index, column: sheetLimits.columns } : { row: sheetLimits.rows, column: index };
    updateFormula();
    rememberGrid();
  }
  function nextVisible(axis: Axis, index: number, step: number, maximum: number): number {
    if (step === 0) return index;
    if (step > 0) return index === maximum ? index : axis.at(axis.offset(index + 1));
    return index === 1 ? index : axis.at(Math.max(0, axis.offset(index) - .01));
  }
  function navigateInput(axis: 'row'|'column', direction: number): void {
    const index = active[axis];
    const coordinate = nextVisible(axis === 'row' ? axes.rows : axes.columns, index, direction,
      axis === 'row' ? sheetLimits.rows : sheetLimits.columns);
    if (coordinate !== index) choose({ ...active, [axis]:coordinate }, true);
  }
  function currentEntry(): FormulaEntry | undefined {
    if (!current) return undefined;
    const id = address(active);
    const original = cells.get(id);
    return { sheetId: current.sheet.id, cell: id, original: original?.formulaBarValue ?? scalar(original?.value), writable: writable() };
  }
  function write(value: string, target = currentEntry()): void {
    if (!target?.writable || writing || value === target.original) return;
    writing = true;
    const pending = options.commit(target.sheetId, target.cell, value, dateOrder);
    app.act(() => pending.finally(() => { writing = false }));
  }
  function editCell(seed?: string): void {
    if (!writable() || edit || writing) return;
    const cell = cells.get(address(active));
    const original = cell?.formulaBarValue ?? scalar(cell?.value);
    if (seed === '=' || seed === undefined && original.startsWith('=')) {
      formulaBar.focus();
      formulaBar.value = seed ?? showFormula(original,active);
      formulaBar.setSelectionRange(formulaBar.value.length, formulaBar.value.length);
      refreshFormulaAssistance();
      return;
    }
    const td = activePane?.surface.querySelector<HTMLTableCellElement>('td[data-cell="' + address(active) + '"]');
    if (!td) { formulaBar.focus(); return }
    const target = currentEntry();
    const editor = input(app.tr('value'), seed ?? cell?.formulaBarValue ?? scalar(cell?.value));
    edit = editor;
    closeQuickFormat?.();
    grid.classList.add('worksheet-editing');
    fillHandle.hidden = fillOptions.hidden = true;
    validationList.hidden = validationPrompt.hidden = true;
    td.replaceChildren(editor);
    editor.focus();
    if (seed === undefined) editor.select();
    else editor.setSelectionRange(seed.length, seed.length);
    let composing = false;
    let commitAfterComposition = false;
    const finish = (commit: boolean) => {
      if (edit !== editor) return;
      edit = undefined;
      grid.classList.remove('worksheet-editing');
      if (td.isConnected) paintCell(td, cell, active, { width: td.offsetWidth, height: td.offsetHeight });
      if (commit) write(editor.value, target);
      schedule();
    };
    editor.addEventListener('compositionstart', () => { composing = true });
    editor.addEventListener('compositionend', () => {
      composing = false;
      if (commitAfterComposition) finish(true);
    });
    editor.addEventListener('keydown', event => {
      if (composing || event.isComposing || !['Enter','Tab','Escape'].includes(event.key)) return;
      event.preventDefault();
      event.stopPropagation();
      const commit = event.key !== 'Escape';
      finish(commit);
      if (commit) navigateInput(event.key === 'Tab' ? 'column' : 'row', event.shiftKey ? -1 : 1);
      activePane?.scroller.focus({ preventScroll: true });
    });
    editor.addEventListener('blur', () => {
      if (composing) commitAfterComposition = true;
      else finish(true);
    }, { once: true });
  }

  function dimensionSpans(axis: 'row'|'column', index: number): SheetAxisSpan[] {
    const other = axis === 'row' ? 'column' : 'row';
    const spans = selectedRanges.map(sheetRange).flatMap(range => range && range.start[other] === 1
      && range.end[other] === (axis === 'row' ? sheetLimits.columns : sheetLimits.rows)
      ? [{ min:range.start[axis], max:range.end[axis] }] : []);
    if (!spans.some(span => span.min <= index && span.max >= index)) return [{ min:index, max:index }];
    const combined: SheetAxisSpan[] = [];
    for (const span of spans.sort((a,b) => a.min-b.min)) {
      const prior = combined.at(-1);
      if (prior && span.min <= prior.max+1) prior.max = Math.max(prior.max,span.max);
      else combined.push(span);
    }
    return combined;
  }

  function headers(pane: GridPane, items: GridItem[], fixed: GridItem[], horizontal: boolean): void {
    const headingStrip = horizontal ? pane.columnHeads : pane.rowHeads;
    if (headingStrip.hidden) return;
    const nodes = (entries: GridItem[], pinned: boolean) => entries.map(item => {
      const axis = horizontal ? axes.columns : axes.rows;
      const title = horizontal ? pane.headingWidth : pane.headingHeight;
      const scroll = horizontal ? scrollX(pane) : pane.scroller.scrollTop;
      const heading = horizontal ? columnCaption(item.index) : String(item.index);
      const node = element('span', pinned ? 'worksheet-fixed-heading' : '', heading);
      const offset = axis.offset(item.index);
      node.dataset.index = String(item.index);
      node.style[horizontal ? 'insetInlineStart' : 'top'] = offset + title - (pinned ? 0 : scroll) + 'px';
      node.style[horizontal ? 'width' : 'height'] = item.size + 'px';
      const sheet = current?.sheet;
      const kind = horizontal ? 'column' : 'row';
      node.dataset.axis = kind;
      const outline = (sheet?.outlineGroups ?? []).filter(group=>group.axis===kind && group.summary===item.index);
      if (sheet && outline.length && changeAxis && !sheet.protection?.sheet) {
        const controls = element('span','worksheet-outline-controls');
        controls.append(...outline.map(group => {
          const dimensions = horizontal ? sheetColumn(group.first)+':'+sheetColumn(group.last) : group.first+':'+group.last;
          const action = group.collapsed ? 'expand' : 'collapse';
          const labelZh = (group.collapsed?'展开':'折叠')+(horizontal?'列组 ':'行组 ')+dimensions;
          const labelEn = (group.collapsed?'Expand':'Collapse')+(horizontal?' column group ':' row group ')+dimensions;
          const control = button(label(labelZh,labelEn),() => app.act(()=>changeAxis({
            kind:'sheet.setOutline',sheetId:sheet.id,action,axis:kind,first:group.first,last:group.last,level:group.level,
          })),undefined,'worksheet-outline-control');
          control.textContent = group.collapsed ? '+' : '−';
          control.setAttribute('aria-expanded',String(!group.collapsed));
          control.title = label(labelZh,labelEn);
          return control;
        }));
        node.append(controls);
      }
      node.addEventListener('pointerdown', event => {
        if (event.button !== 0 || (event.target as HTMLElement).closest('button')) return;
        event.preventDefault();
        activePane = pane;
        selectGridAxis(kind, item.index, event.shiftKey, event.metaKey || event.ctrlKey);
        if (!event.metaKey && !event.ctrlKey) axisDrag = { pointer:event.pointerId,kind,index:item.index };
        pane.scroller.focus({ preventScroll: true });
      });
      if (!resizeGrip || !sheet || !changeAxis) return node;
      const protectedSheet = sheet.protection?.sheet === true;
      const mayFormat = !protectedSheet || (horizontal ? sheet.protection?.formatColumns : sheet.protection?.formatRows) === false;
      const spans = () => dimensionSpans(kind,item.index);
      const combine = (commands: Fields[]): Fields => commands.length === 1 ? commands[0]! : { kind:'document.batch',commands };
      const fit = () => {
        const selected = spans();
        const min = Math.min(origin[kind],extent[kind]), max = Math.max(origin[kind],extent[kind]);
        const axesToFit = selected.length === 1 && selected[0]!.min === selected[0]!.max && item.index >= min && item.index <= max
          ? [{min,max}] : selected;
        app.act(() => changeAxis(combine(axesToFit.map(({min,max}) => sheetAxisFit(sheet.id,kind,min,max)))));
      };
      if (mayFormat) node.append(resizeGrip(horizontal ? label(`调整 ${heading} 列宽`, `Resize column ${heading}`)
        : label(`调整第 ${heading} 行高度`, `Resize row ${heading}`),
        node, sheet.id, kind, item.index, item.size, sheet.layout?.columnDigitWidth ?? 7, fit, spans));
      const visibility = (start: number, end: number, hidden: boolean) => {
        app.act(() => changeAxis(sheetAxisVisibility(sheet.id, kind, start, end, hidden)));
      };
      node.addEventListener('contextmenu', event => {
        event.preventDefault();
        const selected = spans();
        const width = horizontal ? label('列宽','Column width') : label('行高','Row height');
        const size = horizontal ? sheetColumnWidth(item.size,sheet.layout?.columnDigitWidth ?? 7) : sheetRowPoints(item.size);
        const structural = (operation: 'insert'|'delete') => app.act(() => changeAxis(combine(selected.slice().reverse().map(({min,max}) => ({
          kind: 'sheet.' + operation + (horizontal ? 'Columns' : 'Rows'), sheetId:sheet.id,
          [operation === 'insert' ? horizontal ? 'beforeColumn' : 'beforeRow' : horizontal ? 'startColumn' : 'startRow']:min, count:max-min+1,
        })))));
        const anchor = cursor(event);
        app.popups.menu(anchor, [{
          icon: 'plus', label: horizontal ? label('插入列','Insert columns') : label('插入行','Insert rows'),
          disabled: protectedSheet, run: () => structural('insert'),
        }, {
          icon: 'trash-2', label: horizontal ? label('删除列','Delete columns') : label('删除行','Delete rows'),
          disabled: protectedSheet, run: () => structural('delete'),
        }, {
          icon: horizontal ? 'move-horizontal' : 'move-vertical', label: width, disabled: !mayFormat, separated:true,
          run: () => app.form(anchor,[{ id:'size',label:width,type:'number',step:'any',value:String(Number(size.toFixed(2))) }],
            values => changeAxis(sheetAxisSizes(sheet.id,kind,selected,Number(values.size)))),
        }, {
          icon: horizontal ? 'move-horizontal' : 'move-vertical',
          label: horizontal ? label('按内容调整列宽', 'AutoFit Column Width') : label('按内容调整行高', 'AutoFit Row Height'),
          disabled: !mayFormat, run: fit,
        }, { icon: 'eye-off', label: horizontal ? label('隐藏列', 'Hide columns') : label('隐藏行', 'Hide rows'),
          disabled: !mayFormat, run: () => app.act(() => {
            const edits = selected.flatMap(({min,max}) => {
              const action = sheetAxisVisibility(sheet.id,kind,min,max,true);
              return action.kind === 'document.batch' ? action.commands as Fields[] : [action];
            });
            return changeAxis(combine(edits));
          }),
        }, { icon: 'eye', label: horizontal ? label('取消隐藏列','Unhide columns') : label('取消隐藏行','Unhide rows'),
          disabled: !mayFormat, run: () => visibility(selected[0]!.min,selected.at(-1)!.max,false),
        }]);
      });
      if (!mayFormat) return node;
      const previous = offset > 0 ? axis.at(Math.max(0, offset - 0.001)) : 0;
      if (previous < item.index - 1) {
        const first = previous + 1;
        const last = item.index - 1;
        if (!horizontal && sheet.manualHiddenRows
          && ![...sheet.manualHiddenRows, ...(sheet.unattributedHiddenRows ?? [])].some(row => row >= first && row <= last)) return node;
        const hidden = horizontal ? sheetColumn(first) + ':' + sheetColumn(last) : first + ':' + last;
        const caption = horizontal ? label(`取消隐藏列 ${hidden}`, `Unhide columns ${hidden}`)
          : label(`取消隐藏行 ${hidden}`, `Unhide rows ${hidden}`);
        const reveal = button(caption, () => visibility(first, last, false), undefined, 'worksheet-hidden-axis');
        reveal.replaceChildren();
        reveal.dataset.hint = caption;
        reveal.dataset.first = String(first);
        reveal.dataset.last = String(last);
        node.append(reveal);
      }
      return node;
    });
    headingStrip.replaceChildren(...nodes(items, false), ...nodes(fixed, true));
  }

  function makeCell(begin: Address, size: SheetCellSize): HTMLTableCellElement {
    const id = address(begin);
    const cell = element('td');
    cell.title = cell.dataset.cell = id;
    cell.dataset.row = String(begin.row);
    cell.dataset.column = String(begin.column);
    const source = cells.get(id);
    const model = effectiveView()?.showFormulas && source?.formulaBarValue?.startsWith('=')
      ? { ...source, value: source.formulaBarValue, textKind: 'string', richText: undefined } : source;
    paintCell(cell, model, begin, size);
    const difference = differences.get(id);
    if (difference) {
      cell.dataset.sheetDifference = difference;
      const description = difference === 'only-here' ? label('仅此表有内容','Only this sheet contains a value')
        : difference === 'only-other' ? label('仅对照表有内容','Only the other sheet contains a value')
        : label('内容与对照表不同','Content differs from the other sheet');
      cell.title += ' · ' + description;
      cell.setAttribute('aria-description',description);
    }
    markTrace(cell, begin);
    return cell;
  }
  function paintCell(td: HTMLTableCellElement, model: Cell | undefined, position: Address, size: SheetCellSize): void {
    const sheet = current?.sheet;
    const range = filterRange;
    const filter = sheet?.autoFilter;
    const control = sheet && filter && range && position.row === range.start.row
      && position.column >= range.start.column && position.column <= range.end.column
      ? worksheetFilterControl(app, sheet.id, filter, position.column, position.column - range.start.column, changeAxis ? {
        values: async signal => (await options.read({ view:'filter-values',sheet:sheet.id,columnId:position.column-range.start.column },
          AbortSignal.any([signal,options.signal]))).choices as WorksheetFilterValue[],
        dispatch:changeAxis, sortAllowed:!sheet.protection?.sheet || sheet.protection.sort === false,
        filterAllowed:!sheet.protection?.sheet || sheet.protection.autoFilter === false,
      } : undefined) : undefined;
    td.toggleAttribute('data-filter-header', !!control);
    const group = paintSheetPivotCell(td, position, pivotPresentation, label);
    const reserved = (control ? 20 : 0) + (group ? 16 : 0);
    applySheetCell(td, model, reserved ? { ...size, width: Math.max(1, size.width - reserved) } : size);
    if (group) td.append(group);
    if (model?.temporal) td.dataset.temporalKind = model.temporal.kind;
    const diagnostic = model?.styleDiagnostic;
    if (diagnostic) {
      const marker = element('span','worksheet-style-diagnostic');
      marker.dataset.diagnostic = diagnostic.code;
      const value = diagnostic.value.length > 48 ? diagnostic.value.slice(0,45) + '…' : diagnostic.value;
      const report = label(
        `单元格 ${model.ref} 的样式索引“${value}”无效。当前使用样式 ${diagnostic.fallback} 显示。`,
        `Cell ${model.ref} has an invalid style index “${value}”. Display uses style ${diagnostic.fallback}.`
      );
      marker.setAttribute('role','img');
      marker.setAttribute('aria-label',report);
      marker.title = report;
      td.append(marker);
    }
    if (model?.offlineFormula) {
      const {state,sources} = model.offlineFormula;
      const message = state==='cached'
        ? label('外部依赖未载入 · 使用已保存值','External dependency unavailable · Saved value')
        : label('外部依赖未载入 · 暂无缓存','External dependency unavailable · No cached value');
      const marker = icon('circle-alert');
      marker.classList.add('worksheet-offline-formula');
      marker.setAttribute('role','img');
      marker.setAttribute('aria-label',message+' · '+sources.join(', '));
      marker.removeAttribute('aria-hidden');
      const status = element('span','worksheet-formula-source-status');
      status.dataset.formulaCacheState = state;
      status.title = message+' · '+sources.join(', ');
      status.append(marker);
      td.append(status);
    }
    if (model?.cellImage) {
      const image = options.picture(model.cellImage.resourceId);
      image.classList.add('worksheet-cell-image');
      image.setAttribute('alt',model.cellImage.alt ?? '');
      td.querySelector('.worksheet-cell-content')?.replaceChildren(image);
    }
    if (model?.hyperlink) {
      const link = model.hyperlink;
      const destination = link.target ?? link.location;
      if (destination && ['internal','external'].includes(link.kind)) {
        const marker = button(label('打开链接', 'Open link'), event => {
          event.stopPropagation();
          if (link.kind === 'internal') followSheetLocation(destination);
          else if (link.activation === 'confirmation-required' && link.localPath && options.openLocalLink) {
            const path = link.localPath;
            app.popups.menu(event.currentTarget as HTMLElement, [
              { label: label('打开本地文件 ', 'Open local file ') + path, icon: 'open',
                run: () => app.act(() => options.openLocalLink?.(path)) },
            ]);
          } else if (link.activation === 'allowed') {
            try {
              const url = new URL(destination);
              if (['https:','http:','mailto:'].includes(url.protocol)) window.open(url.href,'_blank','noopener,noreferrer');
            } catch { /* The worksheet still displays the exact source link. */ }
          }
        }, 'link', 'worksheet-link');
        marker.dataset.hyperlinkKind = link.kind;
        marker.dataset.hyperlinkTarget = destination;
        marker.title = [link.tooltip,destination].filter(Boolean).join('\n');
        marker.setAttribute('aria-label', label('打开链接 ', 'Open link ') + (link.display || destination));
        marker.disabled = link.activation !== 'allowed'
          && !(link.activation === 'confirmation-required' && link.localPath && options.openLocalLink);
        td.append(marker);
      }
    }
    const reference = address(position);
    const source = sparklines.get(reference);
    const sparkline = source && paintWorksheetSparkline(source, size.width, size.height);
    if (sparkline) td.append(sparkline);
    const review = reviewMarks.get(reference);
    if (sheet && review && options.openAnnotation) {
      const marker = button(label(review === 'note' ? '备注' : '批注', review === 'note' ? 'Note' : 'Comment')
        + ' ' + reference, event => {
        event.stopPropagation();
        choose(position, true);
        options.openAnnotation?.(event.currentTarget as HTMLElement, sheet.id, reference);
      }, undefined, 'worksheet-review-marker');
      marker.textContent = '';
      marker.dataset.annotation = review;
      td.append(marker);
    }
    if (control) td.append(control);
    markConditionalPreview(td, position, model);
    markFormulaReference(td);
  }
  function markConditionalPreview(node: HTMLElement, position: Address, model?: Cell): void {
    const marker = conditionalPreview;
    const covered = marker && marker.sheetId === current?.sheet.id && marker.ranges.some(range =>
      position.row >= range.start.row && position.row <= range.end.row
      && position.column >= range.start.column && position.column <= range.end.column);
    if (!covered) { delete node.dataset.conditionalPreview; return }
    const formatting = model?.conditionalFormatting;
    node.dataset.conditionalPreview = formatting?.ruleIds.includes(marker.id) ? 'applied'
      : formatting?.matchedRuleIds.includes(marker.id) ? 'blocked' : 'covered';
  }
  function markTrace(cell: HTMLElement, point: Address): void {
    const matches = traces.filter(area => area.sheetId === current?.sheet.id && point.row >= area.top && point.row <= area.bottom
      && point.column >= area.left && point.column <= area.right);
    if (matches.length) cell.dataset.formulaTrace = [...new Set(matches.map(area => area.kind))].join(' ');
    else delete cell.dataset.formulaTrace;
  }
  function frozenPanes(): Address {
    const pane = effectiveView()?.pane;
    return pane?.state?.startsWith('frozen') ? { row: pane.ySplit ?? 0, column: pane.xSplit ?? 0 } : { row: 0, column: 0 };
  }
  function tableFor({ rows, columns, fixedRows, fixedColumns }: GridWindow, overlays: ReadonlySet<SheetMerge>): HTMLTableElement {
    const table = element('table', 'grid-table worksheet-window');
    table.setAttribute('aria-label', current?.sheet.name ?? app.tr('worksheet'));
    table.dataset.startRow = String(rows[0]!.index);
    table.dataset.startColumn = String(columns[0]!.index);
    if (fixedRows) table.dataset.fixedRows = '';
    if (fixedColumns) table.dataset.fixedColumns = '';
    table.style.width = columns.reduce((width, column) => width + column.size, 0) + 'px';
    const structure = element('colgroup');
    const heading = element('thead', 'worksheet-accessible-headings');
    const headerRow = element('tr');
    const prefix = table.dataset.headerPrefix = 'sheet-heading-' + readersId + '-' + (++headerSerial);
    const headingColumn = element('col');
    headingColumn.style.width = '0px';
    structure.append(headingColumn);
    headerRow.append(element('td'));
    for (const column of columns) {
      const cell = element('th', '', columnCaption(column.index));
      cell.scope = 'col';
      cell.id = prefix + '-column-' + column.index;
      headerRow.append(cell);
      const col = element('col');
      col.style.width = column.size + 'px';
      structure.append(col);
    }
    heading.append(headerRow);
    const body = element('tbody');
    const merges = current?.sheet.merges?.filter(merge =>
      intersectsSheetMerge(merge, rows[0]!.index, columns[0]!.index, rows.at(-1)!.index, columns.at(-1)!.index)) ?? [];
    for (const row of rows) {
      const tr = element('tr');
      tr.style.height = row.size + 'px';
      const rowTitle = element('th', 'worksheet-accessible-headings', String(row.index));
      rowTitle.scope = 'row';
      rowTitle.id = prefix + '-row-' + row.index;
      tr.append(rowTitle);
      for (const column of columns) {
        const merge = merges.find(item => intersectsSheetMerge(item, row.index, column.index, row.index, column.index));
        const mergedRows = merge && rows.filter(item => item.index >= merge.startRow && item.index <= merge.endRow);
        const mergedColumns = merge && columns.filter(item => item.index >= merge.startColumn && item.index <= merge.endColumn);
        if (merge && (mergedRows?.[0]?.index !== row.index || mergedColumns?.[0]?.index !== column.index)) continue;
        const begin = merge ? { row: merge.startRow, column: merge.startColumn } : { row: row.index, column: column.index };
        const size = { width: mergedColumns?.reduce((width, item) => width + item.size, 0) ?? column.size,
          height: mergedRows?.reduce((height, item) => height + item.size, 0) ?? row.size };
        const cell = merge && overlays.has(merge) ? element('td') : makeCell(begin, size);
        cell.headers = rowTitle.id + ' ' + prefix + '-column-' + column.index;
        cell.setAttribute('aria-colindex', String(column.index));
        cell.setAttribute('aria-rowindex', String(row.index + 1));
        if (merge) { cell.rowSpan = mergedRows?.length ?? 1; cell.colSpan = mergedColumns?.length ?? 1 }
        tr.append(cell);
      }
      body.append(tr);
    }
    table.append(structure, heading, body);
    return table;
  }
  function positionTables(pane: GridPane): void {
    const xOffset = scrollX(pane);
    const yOffset = pane.scroller.scrollTop;
    for (const table of pane.tables) {
      table.style.insetInlineStart = axes.columns.offset(Number(table.dataset.startColumn)) + pane.headingWidth
        + (table.hasAttribute('data-fixed-columns') ? xOffset : 0) + 'px';
      table.style.top = axes.rows.offset(Number(table.dataset.startRow)) + pane.headingHeight
        + (table.hasAttribute('data-fixed-rows') ? yOffset : 0) + 'px';
    }
    positionSheetOverflow(pane.overflow, pane.headingWidth, pane.headingHeight, xOffset, yOffset, rtl());
    const frozen = frozenPanes();
    if (pane.pageBoundaries) positionWorksheetPageBoundaries(pane.pageBoundaries.lines, axes,
      { width: pane.headingWidth, height: pane.headingHeight }, xOffset, yOffset, frozen);
    const span = (axis: Axis, first: number, last: number, split: number, scroll: number) => {
      const start = axis.offset(first) + (first <= split ? scroll : 0);
      let end = axis.offset(last + 1) + (last <= split ? scroll : 0);
      if (first <= split && last > split) end = Math.max(end, axis.offset(split + 1) + scroll);
      return { start, size: Math.max(0, end - start) };
    };
    for (const { merge, table } of pane.mergedTables) {
      const x = span(axes.columns, merge.startColumn, merge.endColumn, frozen.column, xOffset);
      const y = span(axes.rows, merge.startRow, merge.endRow, frozen.row, yOffset);
      table.style.insetInlineStart = x.start + pane.headingWidth + 'px';
      table.style.top = y.start + pane.headingHeight + 'px';
      table.style.width = x.size + 'px';
      table.style.height = y.size + 'px';
    }
  }
  function paint(pane: GridPane, windows: GridWindow[], localCells: Map<string, Cell>, breaks: SheetPageBoundary[][]): void {
    if (edit) return;
    const frozen = frozenPanes();
    const overlays = new Set(current?.sheet.merges?.filter(merge =>
      (merge.startRow <= frozen.row && merge.endRow > frozen.row || merge.startColumn <= frozen.column && merge.endColumn > frozen.column)
      && windows.some(({ rows, columns }) =>
        intersectsSheetMerge(merge, rows[0]!.index, columns[0]!.index, rows.at(-1)!.index, columns.at(-1)!.index))));
    pane.tables = windows.map(window => tableFor(window, overlays));
    pane.mergedTables = [...overlays].map(merge => {
      const table = element('table', 'grid-table worksheet-window worksheet-cross-merge');
      table.insertRow().append(makeCell({ row: merge.startRow, column: merge.startColumn }, {
        width: axes.columns.offset(merge.endColumn + 1) - axes.columns.offset(merge.startColumn),
        height: axes.rows.offset(merge.endRow + 1) - axes.rows.offset(merge.startRow),
      }));
      return { merge, table };
    });
    pane.overflow = effectiveView()?.showFormulas ? [] :
      createSheetOverflow(pane.surface.ownerDocument, localCells.values(), current?.sheet.merges ?? [], axes, frozen, rtl());
    const sheet = current?.sheet;
    const move = options.editable && changeAxis && sheet && !sheet.protection?.sheet ? (boundary: SheetPageBoundary, position: number) => {
      const command = moveWorksheetPageBreak(sheet.id, sheet.printSettings, boundary.axis, boundary.position, position);
      if (command) app.act(() => changeAxis(command));
    } : undefined;
    pane.pageBoundaries = showPageBreaks ? mountWorksheetPageBoundaries(windows.map((window, index) => ({
      fixedRows: window.fixedRows, fixedColumns: window.fixedColumns, boundaries: breaks[index] ?? [],
    })), axes, rtl(), app.language, move) : undefined;
    pane.surface.replaceChildren(...pane.tables, ...pane.overflow.map(layer => layer.element), pane.drawingLayer,
      ...pane.mergedTables.map(entry => entry.table), ...(pane.pageBoundaries ? [pane.pageBoundaries.root] : []));
    positionTables(pane);
  }
  function windowsFor(pane: GridPane): GridWindow[] {
    const { scroller } = pane;
    if (!scroller.clientWidth || !scroller.clientHeight) return [];
    const x = scrollX(pane);
    const y = scroller.scrollTop;
    const frozen = frozenPanes();
    const freezeBottom = axes.rows.offset(frozen.row + 1);
    const freezeWidth = axes.columns.offset(frozen.column + 1);
    const rows = axisItems(axes.rows, Math.max(freezeBottom, y - 50), y + scroller.clientHeight + 64);
    const columns = axisItems(axes.columns, Math.max(freezeWidth, x - 64), x + scroller.clientWidth + 100);
    const pinnedRows = freezeBottom ? axisItems(axes.rows, 0, Math.min(freezeBottom, scroller.clientHeight)) : [];
    const pinnedColumns = freezeWidth ? axisItems(axes.columns, 0, Math.min(freezeWidth, scroller.clientWidth)) : [];
    headers(pane, rows, pinnedRows, false);
    headers(pane, columns, pinnedColumns, true);
    positionTables(pane);
    return [
      { rows, columns }, { rows: pinnedRows, columns, fixedRows: true },
      { rows, columns: pinnedColumns, fixedColumns: true }, { rows: pinnedRows, columns: pinnedColumns, fixedRows: true, fixedColumns: true },
    ].filter(window => window.rows.length && window.columns.length);
  }
  function loadWindow(): void {
    frame = 0;
    initializePanePositions();
    if (!current || print) return;
    const plans = panes.map(pane => ({ pane, windows: windowsFor(pane) }));
    if (edit || !plans.some(plan => plan.windows.length)) return;
    const sheet = current.sheet.id;
    const ranges = plans.map(({ windows }) => windows.map(({ rows, columns }) => ({
      rowStart: rows[0]!.index, columnStart: columns[0]!.index, rowCount: rows.at(-1)!.index - rows[0]!.index + 1,
      columnCount: columns.at(-1)!.index - columns[0]!.index + 1,
    })));
    const compareSheet = options.compareTo?.(sheet);
    const key = JSON.stringify([sheet,compareSheet,ranges]);
    if (key === lastWindow) return;
    lastWindow = key;
    windowRequest?.abort();
    const controller = new AbortController();
    windowRequest = controller;
    void Promise.all(ranges.map(group => Promise.all(group.map(range =>
      options.read({ view: 'grid', sheet, ...range, ...(compareSheet ? { compareSheet } : {}),
        includeTextNeighbors: true, includePageBreaks: showPageBreaks }, controller.signal)))))
      .then(groups => {
        if (controller.signal.aborted || options.signal.aborted) return;
        cells.clear();
        differences.clear();
        const localCells = groups.map(projections => {
          const data = new Map<string, Cell>();
          for (const projection of projections) {
            for (const item of (projection.differences as CellDifference[] | undefined) ?? []) differences.set(item.cell,item.kind);
            for (const row of projection.rows as SheetRows) for (const cell of row.cells) data.set(cell.ref, cell);
            for (const cell of (projection.mergeAnchors as Cell[] | undefined) ?? []) data.set(cell.ref, cell);
            for (const cell of (projection.textNeighbors as Cell[] | undefined) ?? []) data.set(cell.ref, cell);
          }
          for (const [ref, cell] of data) cells.set(ref, cell);
          return data;
        });
        for (const [index, plan] of plans.entries()) paint(plan.pane, plan.windows, localCells[index]!,
          groups[index]!.map(projection => (projection.pageBreaks as SheetPageBoundary[] | undefined) ?? []));
        grid.dataset.documentRevision = String(options.revision);
        updateFormula();
      }).catch(error => {
        if (controller.signal.aborted || options.signal.aborted || error?.name === 'AbortError') return;
        lastWindow = '';
        app.alert(error instanceof Error ? error.message : String(error));
      });
  }
  const cameraPages=new Map<string,Promise<SheetCameraPage>>();
  function paintCamera(node:HTMLElement,drawing:Fields,width:number,height:number,sheet:Sheet):void {
    const source=stringValue(object(drawing.camera).source);
    const id=stringValue(drawing.id);
    if(!source || !id) return;
    let data=cameraPages.get(id);
    if(!data) {
      data=options.read({view:'camera',sheet:sheet.id,source,drawingId:id},options.signal) as unknown as Promise<SheetCameraPage>;
      cameraPages.set(id,data);
    }
    void data.then(async page=>{
      if(options.signal.aborted) return;
      const live=await renderSheetCamera(page,options.pictureUrl);
      if(options.signal.aborted) return;
      Object.assign(live.style,{transformOrigin:'top left',transform:'scale('+width/page.width+','+height/page.height+')'});
      node.replaceChildren(live);
    }).catch(()=>{ /* Retain the native camera fallback picture. */ });
  }
  function clearDrawingSelection(): void {
    drawnSelection?.editor?.stop();
    drawnSelection?.node.classList.remove('office-active-object');
    drawnSelection = undefined;
    options.drawing();
  }
  function nativeDrawingAnchor(kind: unknown, box: DrawingBox): Fields {
    const marker = (x: number,y: number) => {
      const column = axes.columns.at(x), row = axes.rows.at(y);
      return { row,column,rowOffset:Math.max(0,y-axes.rows.offset(row)),columnOffset:Math.max(0,x-axes.columns.offset(column)) };
    };
    if (kind === 'absolute') return { kind,...box };
    const from = marker(box.x,box.y);
    return kind === 'twoCell' ? { kind,from,to:marker(box.x+box.width,box.y+box.height) }
      : { kind:'oneCell',from,width:box.width,height:box.height };
  }
  function drawObjects(pane: GridPane): void {
    const { drawingLayer } = pane;
    const charts: Parameters<typeof mountSheetChartViewport>[1] = [];
    drawingLayer.replaceChildren();
    for (const drawing of current?.sheet.drawings ?? []) {
      const anchor = object(drawing.anchor);
      const position = (target: Fields) => ({ x: axes.columns.offset(numeric(target.column) || 1) + numeric(target.columnOffset),
        y: axes.rows.offset(numeric(target.row) || 1) + numeric(target.rowOffset) });
      const start = anchor.kind === 'absolute' ? { x: numeric(anchor.x), y: numeric(anchor.y) } : position(object(anchor.from));
      const end = position(object(anchor.to));
      const width = anchor.kind === 'twoCell' ? end.x - start.x : numeric(anchor.width);
      const height = anchor.kind === 'twoCell' ? end.y - start.y : numeric(anchor.height);
      const node = element('div', 'worksheet-drawing');
      node.dataset.drawingKind = stringValue(drawing.kind);
      node.dataset.drawingName = stringValue(drawing.name);
      node.dataset.drawingId = stringValue(drawing.id);
      node.dataset.anchorMode = stringValue(object(drawing.anchorSource).editAs);
      node.style.insetInlineStart = start.x + pane.headingWidth + 'px';
      node.style.top = start.y + pane.headingHeight + 'px';
      node.style.width = Math.max(18, width || 280) + 'px';
      node.style.height = Math.max(18, height || 170) + 'px';
      const resource = stringValue(drawing.resourceId ?? object(drawing.image).resourceId);
      const diagnostic = object(drawing.resourceDiagnostic);
      const showUnavailable = (code: string) => {
        node.dataset.resourceState = code;
        const caption = label('图片无法显示', 'Image unavailable');
        const name = stringValue(drawing.name);
        const detail = [name, stringValue(diagnostic.partPath)].filter(Boolean).join(' · ');
        const status = element('span', 'worksheet-drawing-status', caption);
        status.title = [caption, detail].filter(Boolean).join(' · ');
        status.setAttribute('role', 'img');
        status.setAttribute('aria-label', status.title);
        node.replaceChildren(status);
      };
      const control = object(drawing.control);
      if (control.kind === 'checkbox') {
        const title = stringValue(control.label) || stringValue(drawing.name);
        const sheetId = current?.sheet.id;
        const box = element('label','worksheet-form-checkbox');
        const input = element('input');
        input.type = 'checkbox';
        input.checked = control.checked === true;
        input.indeterminate = control.mixed === true;
        input.disabled = !options.editable || !sheetId || !options.axisCommand || control.disabled === true
          || current?.sheet.protection?.sheet === true;
        input.setAttribute('aria-label',title);
        input.addEventListener('click',event => event.stopPropagation());
        input.addEventListener('change', () => {
          const checked = input.checked;
          input.checked = control.checked === true;
          input.indeterminate = control.mixed === true;
          app.act(() => options.axisCommand?.({kind:'sheet.setFormCheckboxState',sheetId,controlId:control.id,checked}));
        });
        box.append(input,element('span','',title));
        node.append(box);
      } else if (drawing.chart) charts.push({ node, render: () => renderOfficeChart(object(drawing.chart)) });
      else if (drawing.slicer) {
        const source=object(drawing.slicer);
        const sheetId=current!.sheet.id;
        const select=options.editable&&source.selectable===true&&options.axisCommand
          ? (items:number[])=>app.act(()=>options.axisCommand?.({kind:'sheet.filterPivotSlicer',sheetId,
            cachePart:source.cachePart,name:source.name,items})) : undefined;
        node.append(paintSavedSlicer(source,label,select));
      }
      else if (drawing.timeline) {
        const source=object(drawing.timeline);
        const sheetId=current!.sheet.id;
        const select=options.editable&&source.selectable===true&&options.axisCommand
          ? (start:string,end:string)=>app.act(()=>options.axisCommand?.({kind:'sheet.filterPivotTimeline',sheetId,
            cachePart:source.cachePart,name:source.name,start,end})) : undefined;
        node.append(paintSheetTimeline(source,label,select));
      }
      else if (resource && drawing.kind==='attachment' && !options.editable && options.downloadAttachment) {
        const sheetId=current?.sheet.id;
        const file=stringValue(object(drawing.attachment).name);
        const control=button(label('下载附件 ','Download attachment ')+file,()=> {
          if(sheetId) app.act(()=>options.downloadAttachment!(sheetId,stringValue(drawing.id)));
        },undefined,'worksheet-attachment-preview');
        control.replaceChildren(paintWorksheetPicture(drawing,options.picture(resource)));
        node.append(control);
      }
      else if (diagnostic.code) showUnavailable(stringValue(diagnostic.code));
      else if (resource) {
        const image = options.picture(resource);
        node.append(paintWorksheetPicture(drawing, image));
        if (drawing.kind === 'image') {
          image.addEventListener('error', () => showUnavailable('decode-error'), { once: true });
          void options.pictureUrl(resource).catch(() => showUnavailable('load-error'));
        }
      }
      else if (drawing.tree) node.append(paintWorksheetShape(object(drawing.tree),undefined,{width,height}));
      else continue;
      if (drawing.camera && current) paintCamera(node,drawing,Math.max(18,width || 280),Math.max(18,height || 170),current.sheet);
      if (options.editable && !drawing.slicer && !drawing.timeline) {
        const sheet = current!.sheet;
        node.tabIndex = 0;
        node.setAttribute('aria-label', stringValue(drawing.name));
        let editor: ReturnType<typeof installSheetDrawingEditor> | undefined;
        const select = () => {
          if (drawnSelection?.node === node) return;
          clearDrawingSelection();
          drawnSelection = { node,editor };
          node.classList.add('office-active-object');
          options.drawing(drawing);
        };
        drawingActivators.set(node,select);
        node.addEventListener('click',select);
        node.addEventListener('keydown',event => {
          if (event.target === node && event.key === 'Enter') { event.preventDefault(); select() }
        });
        if (changeAxis && !sheet.protection?.sheet && !drawing.control && width > 0 && height > 0) {
          editor = installSheetDrawingEditor(app,node,drawing,{...start,width,height},{
            rtl:rtl(),limit:{width:axes.columns.total,height:axes.rows.total},signal:options.signal,
            select:() => { select(); node.focus({preventScroll:true}) },active:() => drawnSelection?.node === node,
            commit:(next,crop) => changeAxis({ kind:crop ? 'sheet.setDrawingCrop' : 'sheet.setDrawingAnchor',
              sheetId:sheet.id,drawingId:drawing.id,anchor:nativeDrawingAnchor(anchor.kind,next), ...(crop ? {crop} : {}) }),
          });
          if (drawing.kind === 'image' && resource && !diagnostic.code) node.addEventListener('contextmenu',event => {
            event.preventDefault();
            select();
            app.popups.menu(cursor(event),[{
              label:label('裁剪图片','Crop picture'),icon:'crop',run:() => editor?.startCrop(),
            }]);
          });
        }
      }
      drawingLayer.append(node);
    }
    pane.cancelChartPreview = charts.length ? mountSheetChartViewport(pane.scroller, charts) : undefined;
  }
  function schedule(): void { if (!frame) frame = requestAnimationFrame(loadWindow) }
  function drawSpecial(sheet: Sheet): void {
    special.dataset.sheetKind = sheet.kind;
    special.setAttribute('aria-label', kindLabel(sheet.kind));
    if (sheet.kind === 'chartSheet') {
      for (const drawing of sheet.drawings ?? []) if (drawing.chart) {
        const plot = element('div', 'worksheet-chartsheet-chart');
        plot.append(renderOfficeChart(object(drawing.chart)));
        special.append(plot);
      }
      if (special.children.length) return;
    }
    const caption = sheet.kind === 'macroSheet'
      ? label('已保留旧式宏表。宏处于停用状态。', 'Legacy macro sheet preserved. Macros are disabled.')
      : sheet.kind === 'dialogSheet'
        ? label('已保留旧式对话表。', 'Legacy dialog sheet preserved.')
        : label('无法读取此图表工作表中的图表。', 'The chart in this chart sheet could not be read.');
    special.append(element('p', 'worksheet-special-info', caption));
  }
  let activeBackground: string | undefined;
  function refreshBackground(): void {
    const resource = current?.sheet.backgroundResourceId;
    if (resource===activeBackground) return;
    activeBackground=resource;
    delete grid.dataset.sheetBackground;
    grid.style.removeProperty('--worksheet-background');
    if (!resource) return;
    void options.pictureUrl(resource).then(url=>{
      if (activeBackground!==resource || options.signal.aborted) return;
      grid.dataset.sheetBackground=resource;
      grid.style.setProperty('--worksheet-background',`url("${url}")`);
    }).catch(()=>undefined);
  }
  function refresh(): void {
    refreshBackground();
    const review = object(current?.sheet.review);
    const notes = Array.isArray(review.classicComments) ? review.classicComments.map(note =>
      [stringValue(object(note).ref), 'note'] as const) : [];
    const threads = Array.isArray(review.conversations) ? review.conversations.map(thread =>
      [stringValue(object(thread).reference), 'thread'] as const) : [];
    reviewMarks = new Map([...notes, ...threads]);
    if (!current) return;
    filterRange = sheetRange(current.sheet.autoFilter?.reference ?? '');
    pivotPresentation = indexSheetPivotPresentation(current.sheet.pivotPresentation);
    sparklines = new Map((current.sheet.sparklines ?? []).map(item => [stringValue(item.targetCell), item]));
    anchoredMerges = new Map((current.sheet.merges ?? []).map(merge => [
      address({ row: merge.startRow, column: merge.startColumn }), merge,
    ]));
    const isGrid = !current.sheet.kind || current.sheet.kind === 'worksheet';
    options.select(current.index);
    if (!isGrid || print) { latestSelection = undefined; summarize() }
    gridButton.setAttribute('aria-pressed', String(!print));
    printButton.setAttribute('aria-pressed', String(print));
    breaksButton.setAttribute('aria-pressed', String(showPageBreaks));
    breaksButton.hidden = !isGrid;
    formula.hidden = !isGrid || print;
    if (!isGrid || print) fillHandle.hidden = true;
    grid.hidden = !isGrid || print;
    gridZoom.hidden = !isGrid || print;
    views.hidden = !isGrid;
    special.hidden = isGrid;
    special.replaceChildren();
    grid.dir = rtl() ? 'rtl' : 'ltr';
    grid.dataset.gridlines = String(effectiveView()?.showGridLines !== false);
    grid.dataset.headings = String(effectiveView()?.showRowColumnHeaders !== false);
    printTools.hidden = !isGrid || !print;
    printViewport.hidden = !isGrid || !print;
    tabButtons.forEach((tab, index) => {
      const selected = available[index]?.index === current?.index;
      tab.setAttribute('aria-selected', String(selected));
      tab.tabIndex = selected ? 0 : -1;
    });
    windowRequest?.abort();
    printRequest?.abort();
    printTools.replaceChildren();
    printViewport.replaceChildren();
    for (const pane of panes) {
      observer.unobserve(pane.scroller);
      pane.cancelChartPreview?.();
      pane.zoomTools?.remove();
    }
    clearDrawingSelection();
    drawingActivators.clear();
    paneHost.replaceChildren();
    panes = [];
    activePane = undefined;
    initialPanePositions = undefined;
    showZoom();
    if (!isGrid) {
      options.selected();
      options.drawing();
      drawSpecial(current.sheet);
      return;
    }
    if (print) {
      const controller = new AbortController();
      printRequest = controller;
      const sheet = current.sheet.id;
      const requested = printReference;
      printReference = undefined;
      app.act(() => mountSheetPrint(app, printViewport, printTools, sheetStorage() + ':print', controller.signal,
        (page, signal, reference) => options.read({ view: 'print', sheet, page, reference }, signal), options.pictureUrl,
        reference => locate(sheet, reference), requested));
    } else {
      axes = sheetAxes(current.sheet.layout);
      const view = sheetSplitPanes(effectiveView(), axes);
      const tracks = (split: number, headings: number) => split
        ? `min(${split + headings}px, 76%) minmax(0, 1fr)` : 'minmax(0, 1fr)';
      paneHost.style.gridTemplateColumns = tracks(view.x, rowHeadingWidth);
      paneHost.style.gridTemplateRows = tracks(view.y, titleHeight);
      panes = view.panes.map(start => createGridPane(app, start));
      const split = panes.length > 1;
      grid.style.zoom = split ? '' : String(singleScale);
      options.drawing();
      for (const pane of panes) {
        pane.scroller.addEventListener('focus', () => {
          if (pane === activePane) updateFormula();
          else activatePane(pane);
        });
        pane.scroller.addEventListener('blur', () => { spokenSelection.textContent = '' });
        pane.frame.addEventListener('pointerdown',() => activatePane(pane),{capture:true});
        if (split) {
          const tools = mountZoomControls(app, zoomHost, sheetStorage() + ':zoom:' + pane.name, scale => {
            pane.scaled.style.setProperty('--worksheet-pane-zoom',String(scale));
            schedule();
          });
          tools.dataset.worksheetPaneZoom = pane.name;
          tools.querySelector('input')?.setAttribute('aria-label',descriptions[pane.name]);
          pane.zoomTools = tools;
        }
        pane.surface.style.blockSize = axes.rows.total + pane.headingHeight + 'px';
        pane.surface.style.inlineSize = axes.columns.total + pane.headingWidth + 'px';
        paneHost.append(pane.frame);
        observer.observe(pane.scroller);
        drawObjects(pane);
      }
      cells.clear();
      lastWindow = '';
      restoreGrid(view);
      updateFormula();
      schedule();
    }
  }
  function changeSheet(index: number): void {
    if (current?.index === index) return;
    if (current && !print) rememberGrid();
    if (entry && !formulaBar.value.startsWith('=')) finishFormula(true);
    current = available.find(item => item.index === index);
    refresh();
  }
  function locate(sheetId: string, reference: string, last = reference): boolean {
    const node = available.find(item => item.sheet.id === sheetId);
    const start = sheetAddress(reference);
    const end = sheetAddress(last);
    if (!node || !start || !end) return false;
    changeSheet(node.index);
    setPrint(false);
    choose(start, true);
    if (reference !== last) choose(end, false, true);
    schedule();
    return true;
  }
  function followSheetLocation(location: string): boolean {
    const target = sheetRange(location);
    const sheet = target?.sheet === undefined ? current?.sheet
      : available.find(({sheet}) => sheet.name.toLowerCase() === target.sheet?.toLowerCase())?.sheet;
    if (sheet && target) return locate(sheet.id,address(target.start),address(target.end));
    const matches = options.definedNames.filter(range => range.name.toLowerCase() === location.toLowerCase());
    const named = matches.find(range => range.scope === current?.sheet.id) ?? matches.find(range => !range.scope);
    return !!(named?.sheet && named.start && locate(named.sheet,named.start,named.end));
  }
  function setPrint(value: boolean): void {
    if (value === print) return;
    if (value) {
      rememberGrid();
      printReference = address(active);
    }
    print = value;
    localStorage.setItem(options.storage + ':view', print ? 'print' : 'grid');
    refresh();
  }
  grid.addEventListener('scroll', event => {
    const pane = panes.find(item => item.scroller === event.target);
    if (!pane || print || initialPanePositions) return;
    movePane(pane, scrollX(pane), pane.scroller.scrollTop);
    rememberGrid();
    schedule();
  }, { capture: true, passive: true, signal: options.signal });
  function activatePane(pane: GridPane): void {
    if (pane === activePane) return;
    activePane = pane;
    updateFormula();
    rememberGrid();
  }
  const cellPosition = (cell: HTMLElement): Address => ({ row:Number(cell.dataset.row),column:Number(cell.dataset.column) });
  const cellAtPoint = (event: MouseEvent) => {
    const cell = document.elementFromPoint(event.clientX,event.clientY)?.closest<HTMLTableCellElement>('td[data-cell]');
    return cell && grid.contains(cell) ? cell : undefined;
  };
  function onSelectionBorder(cell: HTMLTableCellElement, event: MouseEvent): boolean {
    if (!cell.dataset.rangeEdges || options.painter?.active()) return false;
    const edges = cell.dataset.rangeEdges.split(' ');
    const box = cell.getBoundingClientRect();
    const guard = (edge: string, distance: number, length: number) => edges.includes(edge) && Math.abs(distance) <= Math.min(5,length/3);
    return guard('top',event.clientY-box.top,box.height) || guard('bottom',event.clientY-box.bottom,box.height)
      || guard(rtl() ? 'last' : 'first',event.clientX-box.left,box.width)
      || guard(rtl() ? 'first' : 'last',event.clientX-box.right,box.width);
  }
  function showQuickFormat(): void {
    const selection = latestSelection;
    if (!options.quickFormat || !activePane || !selection || entry || edit || supplemental.length || !selection.range.includes(':')) return;
    const panel = options.quickFormat(selection);
    const pane = activePane;
    const anchor = () => {
      if (!pane.scroller.isConnected || grid.hidden) return;
      const visible = pane.scroller.getBoundingClientRect();
      const targets = [...pane.surface.querySelectorAll<HTMLElement>('td[aria-selected=true]')]
        .map(cell => cell.getBoundingClientRect()).filter(box => box.right > visible.left && box.left < visible.right
          && box.bottom > visible.top && box.top < visible.bottom);
      if (!targets.length) return;
      const x = Math.max(visible.left + pane.headingWidth, Math.min(...targets.map(box => box.left)));
      const y = Math.max(visible.top + pane.headingHeight, Math.min(...targets.map(box => box.top)));
      return { x,y,width:1,height:1 };
    };
    if (!panel || !anchor()) return;
    closeQuickFormat?.();
    latestFormatKey = selection.sheet + '!' + selection.range;
    closeQuickFormat = app.popups.toolbar(anchor,panel,() => { closeQuickFormat = undefined; latestFormatKey = undefined });
  }
  function finishRangeDrag(event: PointerEvent, commit: boolean): void {
    const move = rangeDrag;
    if (!move || event.pointerId !== move.pointer) return;
    rangeDrag = undefined;
    delete grid.dataset.rangeDragging;
    paintFillArea();
    if (grid.hasPointerCapture(event.pointerId)) grid.releasePointerCapture(event.pointerId);
    if (!commit || !current || !options.transfer || !move.destination || !move.end
      || address(move.destination) === address(move.source.start)) return;
    app.act(() => options.transfer!({ sheet:current!.sheet.id,source:formatRange(move.source.start,move.source.end),
      destination:move.destination!,end:move.end!,copy:event.ctrlKey || event.metaKey }));
  }
  grid.addEventListener('pointermove', event => {
    if (!rangeDrag) {
      const cell = cellAtPoint(event);
      grid.toggleAttribute('data-range-hover',Boolean(!event.buttons && !entry && cell && onSelectionBorder(cell,event)));
      return;
    }
    if (event.pointerId !== rangeDrag.pointer || Math.hypot(event.clientX-rangeDrag.x,event.clientY-rangeDrag.y) < 4) return;
    const cell = cellAtPoint(event);
    if (!cell) { rangeDrag.destination = undefined; paintFillArea(); return }
    const hit = cellPosition(cell);
    const {source,grabbed} = rangeDrag;
    const row = hit.row + source.start.row - grabbed.row;
    const column = hit.column + source.start.column - grabbed.column;
    const end = { row:row+source.end.row-source.start.row, column:column+source.end.column-source.start.column };
    grid.dataset.rangeDragging = event.ctrlKey || event.metaKey ? 'copy' : 'move';
    const valid = row > 0 && column > 0 && end.row <= sheetLimits.rows && end.column <= sheetLimits.columns;
    rangeDrag.destination = valid ? { row,column } : undefined;
    rangeDrag.end = valid ? end : undefined;
    paintFillArea(valid ? { from:{row,column},to:end } : undefined);
  },{signal:options.signal});
  grid.addEventListener('pointerup', event => finishRangeDrag(event,true),{signal:options.signal});
  grid.addEventListener('lostpointercapture', event => finishRangeDrag(event,false),{signal:options.signal});
  grid.addEventListener('pointercancel', event => finishRangeDrag(event,false),{signal:options.signal});
  grid.addEventListener('contextmenu', event => {
    const cell = (event.target as Element).closest<HTMLTableCellElement>('td[data-cell]');
    const pane = paneAt(event.target);
    if (!options.cellMenu || !pane || !cell || (event.target as Element).closest('input,button,.worksheet-link')) return;
    event.preventDefault();
    closeQuickFormat?.();
    activatePane(pane);
    if (cell.getAttribute('aria-selected') !== 'true') choose(cellPosition(cell));
    pane.scroller.focus({preventScroll:true});
    if (latestSelection) options.cellMenu(cursor(event),cell,latestSelection);
  });
  grid.addEventListener('pointerdown', event => {
    const pane = paneAt(event.target);
    const cell = (event.target as Element).closest<HTMLTableCellElement>('td[data-cell]');
    if (!pane || !cell || event.button !== 0 || event.target instanceof HTMLInputElement
      || (event.target as Element).closest('.worksheet-review-marker, .worksheet-link')) return;
    const target = cellPosition(cell);
    if (entry && current) {
      const source = formulaBar.value;
      const start = formulaBar.selectionStart ?? 0, end = formulaBar.selectionEnd ?? start;
      const marked = useR1C1 ? r1c1FormulaReferences(source,sheetAddress(entry.cell) ?? active).find(
        reference=>start>=reference.start && end<=reference.end) : undefined;
      const span = marked ?? xlsxFormulaPointSpan(source,start,end);
      if (span) {
        event.preventDefault();
        const next = { sheetId: current.sheet.id, anchor: target, end: target };
        formulaDrag = { pointerId: event.pointerId, source, span, point: next };
        pointFormula(formulaDrag);
        return;
      }
      finishFormula(true);
    }
    const source = !event.shiftKey && options.transfer && !entry && onSelectionBorder(cell,event) ? sheetRange(selectedRanges[0] ?? '') : undefined;
    if (source) {
      event.preventDefault();
      activePane = pane;
      pane.scroller.focus({preventScroll:true});
      rangeDrag = { pointer:event.pointerId, x:event.clientX, y:event.clientY, source, grabbed:target };
      grid.setPointerCapture(event.pointerId);
      return;
    }
    drag = event.pointerId;
    activePane = pane;
    choose(target, false, event.shiftKey, !event.shiftKey && (event.ctrlKey || event.metaKey));
    pane.scroller.focus({ preventScroll: true });
  });
  grid.addEventListener('click', event => {
    const pane = paneAt(event.target);
    const cell = (event.target as Element).closest<HTMLTableCellElement>('td[data-cell]');
    if (pane && event.detail === 0 && cell && !(event.target instanceof HTMLInputElement)) {
      activePane = pane;
      choose({ row: Number(cell.dataset.row), column: Number(cell.dataset.column) }, false, event.shiftKey);
      pane.scroller.focus({ preventScroll: true });
    }
  });
  grid.addEventListener('pointermove', event => {
    if (!(event.buttons & 1)) return;
    if (axisDrag?.pointer === event.pointerId) {
      const head = (event.target as Element).closest<HTMLElement>('[data-axis][data-index]');
      const index = Number(head?.dataset.index);
      if (head?.dataset.axis === axisDrag.kind && index && index !== axisDrag.index) {
        axisDrag.index = index;
        selectGridAxis(axisDrag.kind,index,true);
      }
      return;
    }
    const cell = (event.target as Element).closest<HTMLTableCellElement>('td[data-cell]');
    if (!cell) return;
    if (formulaDrag?.pointerId === event.pointerId) {
      const target = { row: Number(cell.dataset.row), column: Number(cell.dataset.column) };
      if (address(target) !== address(formulaDrag.point.end)) {
        formulaDrag.point.end = target;
        pointFormula(formulaDrag);
      }
      return;
    }
    if (event.pointerId !== drag) return;
    if (cell.dataset.cell !== address(extent)) choose({ row: Number(cell.dataset.row), column: Number(cell.dataset.column) }, false, true);
  });
  const stopDragging = (event: PointerEvent) => {
    if (axisDrag?.pointer === event.pointerId) axisDrag = undefined;
    if (drag !== event.pointerId && formulaDrag?.pointerId !== event.pointerId) return;
    const selected = drag === event.pointerId && event.type === 'pointerup';
    drag = undefined;
    formulaDrag = undefined;
    if (!selected || !latestSelection) return;
    if (options.painter?.active()) app.act(() => options.painter!.apply(latestSelection!));
    else if (latestSelection.range.includes(':')) showQuickFormat();
  };
  window.addEventListener('pointerup', stopDragging, { signal: options.signal });
  window.addEventListener('pointercancel', stopDragging, { signal: options.signal });
  grid.addEventListener('dblclick', event => {
    if ((event.target as Element).closest('td[data-cell]')) editCell();
  });
  grid.addEventListener('keydown', event => {
    const pane = panes.find(item => item.scroller === event.target);
    if (!pane) return;
    if (options.editable && !event.altKey && !event.metaKey && !event.ctrlKey && (event.key === 'Process' || event.keyCode === 229)) {
      editCell('');
      return;
    }
    if (event.isComposing) return;
    if (event.key === 'Escape' && rangeDrag) {
      event.preventDefault();
      const pointer = rangeDrag.pointer;
      rangeDrag = undefined;
      delete grid.dataset.rangeDragging;
      paintFillArea();
      if (grid.hasPointerCapture(pointer)) grid.releasePointerCapture(pointer);
      return;
    }
    if (event.key === 'Escape' && options.painter?.active()) {
      options.painter.cancel();
      return;
    }
    if ((event.key === 'Delete' || event.key === 'Backspace') && !event.ctrlKey && !event.metaKey && !event.altKey
        && latestSelection && options.clearCells) {
      event.preventDefault();
      app.act(() => options.clearCells!(latestSelection!));
      return;
    }
    if (event.key === 'Tab' && options.editable && !event.ctrlKey && !event.metaKey && !event.altKey) {
      event.preventDefault();
      navigateInput('column',event.shiftKey ? -1 : 1);
      return;
    }
    if ((event.key === 'ContextMenu' || event.key === 'F10' && event.shiftKey) && latestSelection && options.cellMenu) {
      const cell = pane.surface.querySelector<HTMLElement>('.worksheet-active-cell');
      if (cell) { event.preventDefault(); options.cellMenu(cell,cell,latestSelection); return }
    }
    const shortcut = (event.metaKey || event.ctrlKey) && !event.altKey;
    if (shortcut && event.key.toLowerCase() === 'c' && !event.shiftKey && selectedRanges.length === 1) {
      event.preventDefault();
      if (options.copyNative) app.act(options.copyNative);
      else copySelection(false);
      return;
    }
    if (shortcut && event.key.toLowerCase() === 'x' && !event.shiftKey && selectedRanges.length === 1 && options.cutNative) {
      event.preventDefault();
      app.act(options.cutNative);
      return;
    }
    if (shortcut && event.key.toLowerCase() === 'v' && !event.shiftKey && options.pasteNative) {
      event.preventDefault();
      app.act(options.pasteNative);
      return;
    }
    if (shortcut && event.key === '1' && !event.shiftKey && latestSelection && options.numberFormat) {
      event.preventDefault();
      options.numberFormat(formulaBar, latestSelection);
      return;
    }
    if (event.altKey && event.key === 'ArrowDown' && !validationList.hidden) {
      event.preventDefault();
      openValidationChoices();
      return;
    }
    if (event.altKey) return;
    if (event.key === ' ' && (shortcut || event.shiftKey)) {
      event.preventDefault();
      selectGridAxis(shortcut ? 'column' : 'row', shortcut ? active.column : active.row);
      return;
    }
    if (event.key === 'Escape' && !validationPrompt.hidden) {
      event.preventDefault();
      dismissedPrompt = validationSelection;
      validationPrompt.hidden = true;
      return;
    }
    if (event.key === 'F2' || event.key === 'Enter' && options.editable) { event.preventDefault(); editCell(); return }
    if (options.editable && !event.metaKey && !event.ctrlKey && Array.from(event.key).length === 1) {
      event.preventDefault();
      editCell(event.key);
      return;
    }
    const leading = rtl() ? 1 : -1;
    const step = { ArrowLeft: [0, leading], ArrowRight: [0, -leading], ArrowUp: [-1, 0], ArrowDown: [1, 0] }[event.key];
    if (event.key === 'End' && (event.metaKey || event.ctrlKey) && current) {
      event.preventDefault();
      choose(current.sheet.usedCell ?? { row: current.sheet.maxRow, column: current.sheet.maxColumn }, true, event.shiftKey);
    } else if (step && !event.metaKey && !event.ctrlKey) {
      event.preventDefault();
      const from = event.shiftKey ? extent : active;
      const merged = !event.shiftKey ? mergeAt(from) : undefined;
      const row = step[0]! > 0 ? merged?.endRow ?? from.row : from.row;
      const column = step[1]! > 0 ? merged?.endColumn ?? from.column : from.column;
      choose({ row: nextVisible(axes.rows, row, step[0]!, sheetLimits.rows),
        column: nextVisible(axes.columns, column, step[1]!, sheetLimits.columns) }, true, event.shiftKey);
    }
  });
  nameBox.addEventListener('keydown', event => {
    if (event.key !== 'Enter' || event.isComposing) return;
    event.preventDefault();
    const value = nameBox.value.trim();
    followSheetLocation(useR1C1 ? readR1C1Address(value,active) : value);
    activePane?.scroller.focus({ preventScroll: true });
    updateFormula();
  });
  function finishFormula(commit: boolean): void {
    const target = entry ?? currentEntry();
    const edited = formulaBar.value;
    entry = undefined;
    point = undefined;
    formulaDrag = undefined;
    if (commit) write(useR1C1 && target ? readR1C1Formula(edited,sheetAddress(target.cell) ?? active) : edited,target);
    formulaBar.blur();
    const original = target && available.find(item => item.sheet.id === target.sheetId);
    if (original) changeSheet(original.index);
    updateFormula();
    activePane?.scroller.focus({ preventScroll: true });
  }
  function pointFormula(gesture: FormulaDrag): void {
    if (!entry || !current) return;
    const { anchor, end } = gesture.point;
    const first = address({ row: Math.min(anchor.row, end.row), column: Math.min(anchor.column, end.column) });
    const last = address({ row: Math.max(anchor.row, end.row), column: Math.max(anchor.column, end.column) });
    const qualifier = entry.sheetId !== current.sheet.id ? "'" + current.sheet.name.replaceAll("'", "''") + "'!" : '';
    const reference = qualifier + first + (first === last ? '' : ':' + last);
    const value = showFormula('='+reference,sheetAddress(entry.cell) ?? active).slice(1);
    formulaBar.value = gesture.source.slice(0, gesture.span.start) + value + gesture.source.slice(gesture.span.end);
    formulaBar.focus({ preventScroll: true });
    formulaBar.setSelectionRange(gesture.span.start, gesture.span.start + value.length);
    point = gesture.point;
    updateFormula();
  }
  formulaBar.addEventListener('focus', () => {
    if (writable()) entry ??= currentEntry();
    refreshFormulaAssistance();
  });
  formulaBar.addEventListener('input', () => {
    if (point) { point = undefined; updateFormula() }
    else refreshFormulaAssistance();
  });
  for (const event of ['blur','click','keyup','selectionchange']) formulaBar.addEventListener(event,refreshFormulaAssistance);

  formulaBar.addEventListener('keydown', event => {
    if (event.isComposing || formulaBar.readOnly) return;
    if (!event.altKey && (event.key === 'F4' || event.metaKey && event.key.toLowerCase() === 't')) {
      const start = formulaBar.selectionStart ?? 0, end = formulaBar.selectionEnd ?? start;
      const origin = entry ? sheetAddress(entry.cell) ?? active : active;
      const marked = useR1C1 ? r1c1FormulaReferences(formulaBar.value,origin).find(reference=>start>=reference.start && end<=reference.end) : undefined;
      const native = marked ? cycleXlsxFormulaReference('='+marked.reference,1,1+marked.reference.length) : undefined;
      const cycled = marked && native ? { span:{start:marked.addressStart,end:marked.end}, replacement:showR1C1Formula('='+native.replacement,origin).slice(1) }
        : !useR1C1 ? cycleXlsxFormulaReference(formulaBar.value,start,end) : undefined;
      if (!cycled) return;
      event.preventDefault();
      formulaBar.setRangeText(cycled.replacement, cycled.span.start, cycled.span.end, 'select');
      refreshFormulaAssistance();
      return;
    }
    if (!['Enter','Escape','Tab'].includes(event.key)) return;
    event.preventDefault();
    finishFormula(event.key !== 'Escape');
    if (event.key === 'Tab') navigateInput('column',event.shiftKey ? -1 : 1);
  });
  const observer = new ResizeObserver(schedule);
  options.signal.addEventListener('abort', () => {
    closeQuickFormat?.();
    observer.disconnect();
    cancelAnimationFrame(frame);
    windowRequest?.abort();
    printRequest?.abort();
    summaryRequest?.abort();
    clearTimeout(summaryTimer);
    summary.remove();
    breaksButton.remove();
    gridZoom.remove();
    for (const pane of panes) {
      pane.zoomTools?.remove();
      pane.cancelChartPreview?.();
    }
  }, { once: true });
  refresh();
  if (current?.sheet.id === options.retainDrawing?.sheet) {
    const node = [...drawingActivators.keys()].find(item => item.dataset.drawingId === options.retainDrawing?.id);
    if (node) drawingActivators.get(node)?.();
  }
  return {
    cropSelectedPicture: () => drawnSelection?.editor?.startCrop(),
    retry(sheetId: string, cell: string, attempted: string) {
      queueMicrotask(() => {
        const selected = currentEntry();
        if (selected?.sheetId !== sheetId || selected.cell !== cell || options.signal.aborted) return;
        formulaBar.focus();
        formulaBar.value = attempted;
        formulaBar.select();
      });
    },
    locate,
    activate(sheetId: string) {
      const match=available.find(item=>item.sheet.id===sheetId);
      if (match) changeSheet(match.index);
    },
    refreshComparison() { if (!options.signal.aborted) schedule() },
    refreshLiveValues() { lastWindow = ''; if (!options.signal.aborted) schedule() },
    selectionAnchor,
    restoreSelection,
    focus: () => activePane?.scroller.focus({preventScroll:true}),
    offerFillChoice(choice: SheetGestureFill) {
      fillChoice = choice;
      if (latestSelection?.sheet === choice.sheet) updateFormula();
    },
    setPainter: (active: boolean) => grid.toggleAttribute('data-format-painter',active),
    remember: rememberGrid,
    formulaViewport() {
      if (!current || !activePane || print) return undefined;
      const panes = frozenPanes();
      const row = axes.rows.at(panes.row ? 0 : activePane.scroller.scrollTop);
      const column = axes.columns.at(panes.column ? 0 : scrollX(activePane));
      return { sheetId: current.sheet.id, reference: address({ row, column }) };
    },
    trace(areas: readonly SheetTrace[]) {
      traces = areas;
      for (const cell of grid.querySelectorAll<HTMLElement>('td[data-row][data-column]')) {
        markTrace(cell, { row: Number(cell.dataset.row), column: Number(cell.dataset.column) });
      }
    },
    previewConditional(sheetId: string, rule?: SheetConditionalRule) {
      conditionalPreview = rule ? { sheetId, id: rule.id, ranges: rule.ranges.map(sheetRange).filter(range => range !== undefined) } : undefined;
      for (const cell of grid.querySelectorAll<HTMLElement>('td[data-row][data-column]')) {
        markConditionalPreview(cell, { row: Number(cell.dataset.row), column: Number(cell.dataset.column) }, cells.get(cell.dataset.cell ?? ''));
      }
    },
    print: () => setPrint(true),
    commitInput() {
      if (entry || document.activeElement === formulaBar) finishFormula(true);
      else edit?.blur();
    },
  };
}
