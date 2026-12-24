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
import type { SourceCommand, SpreadsheetEdit, SingleEdit, SheetSelection } from './sheet-workbench.js';
import { readFilterChoices, readPages } from './sheet-action-results.js';
import { noteAnchor, readGridWindow, type CellDifference } from './sheet-grid-results.js';
import { optionalField, omitUndefined, itemAt, isList, numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import { isSheetList, isNumberList, isStringList, isSheetRecord, readSheetSettings, isAbortError } from './sheet-inputs.js';
import { longDigitString, numericTarget } from './sheet-value-entry.js';
import type { sheetFormNumbers } from './sheet-form-number.js';
import { worksheetColumnHeading, worksheetRowHeading, worksheetFitRows, worksheetFitColumns, worksheetScreen, worksheetScreenAxes, worksheetPanes, type GridTypeface } from './sheet-screen.js';
import {pivotReference} from './sheet-pivot-reference.js';
import {sheetSelectionSummary} from './sheet-selection-summary.js';
import {bindSheetViewport} from './sheet-window-state.js';
import {defaultHighlight,sheetHighlight} from './sheet-highlight.js';
import {openSheetPivotFieldFilter} from './sheet-pivot-field-filter.js';
import {openQueryPivotFilter,queryReport} from './sheet-query-pivot.js';
import {calculationDescription,commonFunctions,functionName,rememberFunction} from './sheet-function-catalog.js';
import type { SheetParticipant } from '@mokrew/contracts/document-engine';
import { intersectsSheetMerge, sheetAddress, sheetAxes, sheetDrawingBox, sheetColumn, sheetRowPoints, sheetCellWritable, sheetLimits, sheetRange, sheetRangeAxis } from '@mokrew/document/sheet-layout';
import type { SheetLayout, SheetMerge, SheetPageBoundary, SheetPaneName, SheetPrintPage, SheetProtectionRanges, SheetView } from '@mokrew/document/sheet-layout';
import { cycleXlsxFormulaReference, xlsxFormulaPointSpan } from '@mokrew/xlsx-shared/formula-entry';
import type { FormulaSpan } from '@mokrew/xlsx-shared/formula-entry';
import { diagnoseXlsxFormula } from '@mokrew/document/xlsx/formula-language';
import { button, cursor, element, icon, input } from '@mokrew/workbench/ui/elements';
import { textReplacement } from '@mokrew/document/ui/document-inline';
import { openSheetZoom, setupWorksheetZoomScrollbar, worksheetFitScale, worksheetZoomBounds } from './sheet-zoom.js';
import type { worksheetZoomEdits } from './sheet-zoom-state.js';
import { mountZoomControls } from '@mokrew/document/ui/document-pages';
import { mountSheetPrint } from './sheet-print-view.js';
import { applySheetCell, paintConditionalVisual, scalar, sheetBorderWidth } from './sheet-cell.js';
import type { SheetBorderSide } from './sheet-cell.js';
import type { SheetCellSize } from './sheet-cell.js';
import { createSheetOverflow, positionSheetOverflow } from './sheet-overflow.js';
import { openSheetFunctionWizard } from './sheet-function-wizard.js';
import { sheetFormulaAssist } from './sheet-formula-assist.js';
import type { FormulaMark } from './sheet-formula-assist.js';
import { createSheetFormulaCompletion } from './sheet-formula-completion.js';
import type { FormulaTable } from './sheet-formula-completion.js';
import { installSheetFormulaBarResize } from './sheet-formula-bar.js';
import { mountSheetNoteBubbles } from './sheet-note-bubble.js';
import type { SheetNoteAnchor, SheetNoteBox, SheetReviewHint } from './sheet-note-bubble.js';
import { readR1C1Address, readR1C1Formula, r1c1Address, r1c1FormulaReferences, showR1C1Formula } from './sheet-reference-notation.js';
import { sheetAxisFit, sheetAxisSizes, sheetAxisVisibility, sheetColumnFieldWidth, sheetDimensionDrag } from './sheet-dimensions.js';
import type { SheetAxisCommand, SheetAxisSpan } from './sheet-dimensions.js';
import { mountWorksheetPageBoundaries, moveWorksheetPageBreak, positionWorksheetPageBoundaries } from './sheet-page-boundaries.js';
import type { WorksheetPageBreaks } from './sheet-page-boundaries.js';
import { worksheetFilterControl } from './sheet-filter-tools.js';
import type { WorksheetAutoFilter, WorksheetSortState } from './sheet-filter-tools.js';
import type { Cell } from './sheet-cell.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { sheetFontFlags } from './sheet-edit-controls.js';
import type { Anchor, MenuAction } from '@mokrew/workbench/ui/elements';
import { worksheetTabInteractions } from './sheet-tab-interactions.js';
import { worksheetTabStrip } from './sheet-tab-strip.js';
import { worksheetObjectSelection } from './sheet-object-selection.js';
import { arrangeDrawings, anchorCommand } from './sheet-drawing-arrange.js';
import { formControlDeletion } from './sheet-object-removal.js';
import { installSheetDrawingEditor } from './sheet-drawing-edit.js';
import type { DrawingBox } from './sheet-drawing-edit.js';
import { positionValidationPrompt, type SheetValidationRule, type SheetValidationCollection } from './sheet-validation.js';
import type { SheetConditionalRule } from './sheet-conditional-format.js';
import { renderOfficeChart } from './sheet-chart-render.js';
import { mountSheetChartViewport } from './sheet-chart-viewport.js';
import { installSheetPictureHitTest, paintWorksheetPicture, paintWorksheetShape } from './sheet-drawing-source.js';
import { renderSheetCamera, cameraPage, type SheetCameraPage } from './sheet-camera.js';
import { paintWorksheetSparkline } from './sheet-sparkline.js';
import { paintSavedSlicer } from './sheet-slicer.js';
import { paintSheetTimeline } from './sheet-timeline.js';
import { indexSheetPivotPresentation, paintSheetPivotCell } from './sheet-pivot-cell.js';
import type { PivotPresentation } from './sheet-pivot-cell.js';
import { sheetDateOrders, type SheetDateOrder } from './sheet-date-entry.js';
import type { SheetClipboardSource, SheetPasteChoice } from './sheet-clipboard.js';
import { combineSheetSelections, selectionBox, selectionContains, subtractSheetSelection } from './sheet-selection.js';
import {sheetOutlineActions} from './sheet-outline-tools.js';
import {outlineChange,showOutlineNotice,type OutlineChange} from './sheet-outline-notice.js';
import { mountSheetOutline, sheetOutlineDepth, sheetOutlineLane } from './sheet-outline.js';
import type { SheetOutline, SheetOutlineGroup } from './sheet-outline.js';
import { mountSheetSplitters, splitEdge, stepSplitEdge, type SplitEdge } from './sheet-split.js';
import { sheetNumberField } from './sheet-number-field.js';
import { installSheetChartSelection } from './sheet-chart-selection.js';
import type { ChartHitList } from '@mokrew/document/ui/office-chart-hit';
import { mountSheetTouch } from './sheet-touch.js';

type Fields = Record<string, unknown>;
// The increment belongs to the arrows. A linked cell or a dragged thumb
// can hold any integer in the range, including values between arrow steps.
function mountFormNumber(input:HTMLInputElement,control:Fields,put:(value:number|((current:number)=>number))=>void,tall:boolean) {
  const min=Number(control.min),max=Number(control.max??100),step=Number(control.step);
  const next=(value:number,delta:number)=>Math.max(min,Math.min(max,value+delta));
  input.type=control.kind==='spin'?'number':'range';
  input.min=String(min);
  input.max=String(max);
  input.step='1';
  input.value=String(control.value);
  const committed=input.value;
  let previous=input.valueAsNumber;
  let increment:number|undefined;
  if(input.type==='range'){
    // An explicit axis survives a resize. Some imported controls omit
    // the axis, in which case use the actual worksheet drawing bounds.
    const verticalTrack=control.horizontal!==true&&(object(control.options).horiz===false||tall);
    input.setAttribute('aria-orientation',verticalTrack?'vertical':'horizontal');
    if(verticalTrack){
      input.style.writingMode='vertical-lr';
      input.dir='ltr';
    }
    input.onkeydown=event=>{
      if(event.isComposing || event.defaultPrevented || input.disabled)return;
      const vertical=event.key==='ArrowUp'?1:event.key==='ArrowDown'?-1:0;
      const horizontal=event.key==='ArrowRight'?1:event.key==='ArrowLeft'?-1:0;
      if(!vertical&&!horizontal)return;
      event.preventDefault();
      const direction=verticalTrack ? -vertical||horizontal
        : vertical||(getComputedStyle(input).direction==='rtl'?-horizontal:horizontal);
      put(current=>next(current,direction*step));
    };
  }else{
    input.oninput=event=>{
      // The native spin buttons and arrow keys emit an Event. Typed edits
      // emit an InputEvent and must keep the entered value.
      increment=undefined;
      const delta=input.valueAsNumber-previous;
      if(event.isTrusted && !(event instanceof InputEvent) && Math.abs(delta)===1){
        increment=delta*step;
        input.valueAsNumber=next(previous,increment);
      }
      previous=input.valueAsNumber;
    };
  }
  input.onchange=()=>{
    // Keep the committed value and step origin until the next AST revision.
    // A rejected edit (including a blocked return cell) has no repaint.
    const value=input.valueAsNumber;
    input.value=committed;
    previous=input.valueAsNumber;
    const delta=increment;
    increment=undefined;
    if(delta!==undefined)put(current=>next(current,delta));
    else if(value!==control.value)put(value);
  };
}

type SavedWorkbookView = { name: string; guid: string; activeSheet: number };
type SavedSheetView = SheetView & { guid: string; scale?:number; selection?: NonNullable<SheetView['selections']>[number] & {ranges?:string[]} };
type SheetTable = FormulaTable & { id:string; headerRowCount?:number; totalsRowCount?:number; totalsRowShown?:boolean;
  filter?:WorksheetAutoFilter; sortState?:WorksheetSortState; columns:{name:string;totalsRowFunction?:string}[] };
type IgnoredSheetError = Fields & {ranges:string[];evalError?:boolean;numberStoredAsText?:boolean};
type Sheet = { id: string; name: string; kind?: string; maxRow: number; maxColumn: number; layout?: SheetLayout; gridTypeface?: GridTypeface; state?: string;
  spills?: { anchor: string; range: string; blocked: boolean }[];
  outlineGroups?: SheetOutlineGroup[]; backgroundResourceId?: string; usedCell?: Address; tabColorRgb?: string; printArea?: string; printSettings?: WorksheetPageBreaks; customViews?: SavedSheetView[]; macroLocale?: string;
  dataValidations?: SheetValidationRule[]; dataValidationCollections?: SheetValidationCollection; pivotPresentation?: PivotPresentation; sparklines?: Fields[];
  view?: SheetView & { workbookViewId?: number }; review?: Fields; drawings?: Fields[]; merges?: SheetMerge[]; autoFilter?: WorksheetAutoFilter;
  sortState?: WorksheetSortState;
  ignoredErrors?: IgnoredSheetError[];
  pivotReports?: {name:string;reference?:string;showHeaders?:boolean;location?:Fields;rowField?:number;columnField?:number|null;
    localQuery?:boolean;pageField?:number;valueField?:number}[];
  manualHiddenRows?: number[]; filteredHiddenRows?: number[]; unattributedHiddenRows?: number[]; tables?: SheetTable[];
  protection?: { sheet?: boolean; objects?: boolean; selectLockedCells?:boolean; selectUnlockedCells?:boolean; formatColumns?: boolean; formatRows?: boolean; sort?: boolean; autoFilter?: boolean }; protectedRanges?: SheetProtectionRanges };
type Address = { row: number; column: number };
type SelectionRange = NonNullable<ReturnType<typeof sheetRange>>;
export type SheetGestureFill = { sheet: string; range: string; source: string; mode: 'repeat'|'series'|'shrink'|'formats'|'unformatted';
  doubleClick?: boolean; sequence?: boolean; transaction?: {id:string;revision:number} };
export type SheetRangeTransfer = { sheet: string; source: string; destination: Address; end: Address; copy: boolean; insert?: 'right'|'down';
  reorder?: {axis:'row'|'column';before:number} };
type PainterChoice={sheet:string;range:string;choose(action:'repeat'|'below'|'equal'):Promise<void>};
export type SheetFormatPainter = { sheetId:string; cell:string; range:string; persistent:boolean };
export type SheetViewAnchor = { sheet: string; active: Address; origin: Address; extent: Address;
  additional: SelectionRange[]; pane?: SheetPaneName; visibleRange?: string };
export type SheetInputChange = { before: SheetViewAnchor; after: SheetViewAnchor; revision: number; textOnly: boolean; numberFormat?: string;
  richTextEdits?: ReturnType<typeof textReplacement>[]; groupedSheets?: readonly string[] };
export type SheetInputResult = 'applied' | 'cancelled' | 'retry';
type GridPreferences = { row: boolean; column: boolean; eye: boolean };
type FormulaEntry = { sheetId: string; cell: string; original: string; writable: boolean; textOnly: boolean; numeric: boolean; numberFormat?: string };
type CellDraft = FormulaEntry & { selection: SheetViewAnchor; input: HTMLTextAreaElement; mode: 'input' | 'edit';
  richText?: { text: string; edits: ReturnType<typeof textReplacement>[] }; groupedSheets?: readonly string[];
  inputTouched?: boolean; formulaIssue?: string; autoSumName?:string };
type FormulaPoint = { sheetId: string; anchor: Address; end: Address; adjusting?: boolean };
type ReferenceHandle = { row?: 'start'|'end'; column?: 'start'|'end' };
type ReferenceOperands = { qualifier: string; first: string; last: string };
type FormulaAdjustment = ReferenceOperands & { bounds: SelectionRange; grabbed: Address; grip?: ReferenceHandle };
type FormulaDrag = { source: string; span: FormulaSpan; point: FormulaPoint; previous?: FormulaPoint; adjustment?: FormulaAdjustment };
type DefinedRange = { name: string; scope?: string; sheet?: string; start?: string; end?: string };
type Axis = ReturnType<typeof sheetAxes>['rows'];

const directScrollLimit = 1_000_000;
function remapSheetScroll(offset:number, from:number, to:number): number {
  const value = Math.min(Math.max(0,offset),from);
  const direct = Math.min(directScrollLimit,from,to);
  if (from===to || value<=direct || from===direct) return value;
  return direct+(value-direct)*(to-direct)/(from-direct);
}
type GridItem = { index: number; size: number };
type GridWindow = { rows: GridItem[]; columns: GridItem[]; fixedRows?: boolean; fixedColumns?: boolean };
type PageWindow = { boundaries: SheetPageBoundary[]; pages: SheetPrintPage[] };

type GridPane = {
  name: SheetPaneName; rowBand: number; columnBand: number; headingWidth: number; headingHeight: number;
  frame: HTMLElement; scaled: HTMLElement; zoomTools?: HTMLElement; scroller: HTMLElement; surface: HTMLElement; rowHeads: HTMLElement; columnHeads: HTMLElement;
  corner: HTMLButtonElement;
  rowOutline?: SheetOutline; columnOutline?: SheetOutline;
  drawingLayer: HTMLElement; drawings: {node:HTMLElement;x:number;y:number;fixedRow:boolean;fixedColumn:boolean}[];
  cancelChartPreview?: () => void;
  traceLayer: HTMLElement;
  tables: HTMLTableElement[]; mergedTables: { merge: SheetMerge; table: HTMLTableElement }[];
  overflow: ReturnType<typeof createSheetOverflow>; pageBoundaries?: ReturnType<typeof mountWorksheetPageBoundaries>; lastX: number; lastY: number;
};
type PaneStart = ReturnType<typeof worksheetPanes>['panes'][number];
type CellDrag = { pointerId: number; pane: GridPane; startX: number; startY: number;
  x: number; y: number; captured: boolean; previous?: SheetViewAnchor; toggle?: Address;
  edges?: { row: SplitEdge; column: SplitEdge }; crossed?: boolean };
type EdgePointer = {pane:GridPane; x:number; y:number};
type RangePointer = EdgePointer & {pointer:number; startX:number; startY:number; moved:boolean; frame:number; time:number};
type TableResize = RangePointer & {table:SheetTable; bounds:SelectionRange; target?:SelectionRange; issue?:string};
type ChartRange = { field:'categoriesFormula'|'valuesFormula'; bounds:SelectionRange };
type ChartRanges = { sheet:string; drawingId:string; series:number; name:string; ranges:ChartRange[] };
export type SheetTrace = {
  kind: 'precedents' | 'dependents'; sheetId: string; top: number; bottom: number; left: number; right: number;
  source: { sheetId:string; cell:string };
};
type SheetOptions = {
  zoomEdits?:ReturnType<typeof worksheetZoomEdits>;
  circledValidationSheets?:Set<string>;
  finalized?: boolean;
  resumeEditing?: () => Promise<void>;
  referenceMode?: 'A1' | 'R1C1';
  calculation?: Fields;
  auditFormula?: (direction:'errors'|'precedents',anchor:HTMLElement)=>void;
  sheets: Sheet[];
  definedNames: readonly DefinedRange[];
  reservedNames?:readonly string[];
  customViews: readonly SavedWorkbookView[];
  initial: number;
  statusTools: HTMLElement;
  numberFormat?: (anchor: HTMLElement, selection: SheetSelection) => void;
  companion?: (kind: 'new' | 'compare') => void;
  companionControls?:()=>{canLink():boolean;linked():boolean;toggle():void;reset():void}|undefined;
  compareTo?: (sheet: string) => string | undefined;
  clearTrace?: () => void;
  copyNative?: () => Promise<void>;
  cutNative?: () => Promise<void>;
  clipboardSource?: () => SheetClipboardSource | undefined;
  clearClipboardSource?: (force?: boolean) => boolean;
  toggleFilter?: () => void;
  spell?: (anchor:HTMLElement,selection:SheetSelection)=>void;
  cellMenu?: (anchor: Anchor, cell: HTMLElement, selection: SheetSelection) => void;
  pictureMenu?: (sheet:string,ranges:readonly string[])=>MenuAction;
  quickFormat?: (selection: SheetSelection) => HTMLElement | undefined;
  clearCells?: (selection: SheetSelection) => Promise<void>;
  transfer?: (edit: SheetRangeTransfer, anchor: Anchor) => Promise<void>;
  painter?: { active(): boolean; cancel(): void; apply(selection: SheetSelection): Promise<void> };
  pasteNative?: () => Promise<void>;
  fill?: (edit: SheetGestureFill) => Promise<void>;
  smartFill?: (edit: SheetGestureFill) => void;
  resizeTable?: (sheet: string, table: string, range: string) => Promise<void>;
  select: (index: number) => void;
  storage: string;
  editable: boolean;
  revision: number;
  signal: AbortSignal;
  read: (args: Fields, signal: AbortSignal) => Promise<Fields>;
  commit: (sheet: string, cell: string, text: string, dateOrder: SheetDateOrder | undefined, change: SheetInputChange) => Promise<SheetInputResult>;
  commitValue: (sheet: string, cell: string, value: string | number | boolean | null) => Promise<void>;
  selected: (selection?: SheetSelection) => void;
  picture: (resource: string) => HTMLElement;
  pictureUrl: (resource: string) => Promise<string>;
  drawing: (drawing?: Fields) => void;
  chartAction?:(name:string)=>void;
  copyChart?: (sheet:string,drawingId:string,width:number,height:number)=>Promise<void>;
  formNumbers?: ReturnType<typeof sheetFormNumbers>;
  retainDrawing?: { sheet: string; id: string; seriesIndex?:number; previous?:string[] };
  traces?: readonly SheetTrace[];
  sheetTools?: (anchor: HTMLElement, sheet?: Sheet,named?:boolean) => void;
  tabCommands?: Parameters<typeof worksheetTabInteractions>[3];
  group?: { sheets: readonly string[]; changed(sheets: string[]): void };
  axisCommand?: SheetAxisCommand;
  downloadAttachment?: (sheetId:string,drawingId:string)=>Promise<void>;
  openLocalLink?: (path: string) => Promise<void>;
  editHyperlink?: (anchor:Anchor,sheet:string,range:string,link:NonNullable<Cell['hyperlink']>)=>void;
  openAnnotation?: (anchor: HTMLElement, sheetId: string, cell: string) => void;
};
let readerSequence = 0;
const rowHeadingWidth = 32;
const fillMarkSize = 7;
const address = ({ row, column }: Address) => sheetColumn(column) + row;

function createGridPane(app: Workbench, start: PaneStart, leftInset: number, topInset: number): GridPane {
  const frame = element('div', 'worksheet-pane');
  frame.dataset.pane = start.name;
  const scaled = element('div','worksheet-scaled-pane');
  const scroller = element('div', 'worksheet-scroll');
  const surface = element('div', 'worksheet-surface');
  const rowHeads = element('div', 'worksheet-row-heads');
  const columnHeads = element('div', 'worksheet-column-heads');
  const headingWidth = start.columnBand ? 0 : leftInset;
  const headingHeight = start.rowBand ? 0 : topInset;
  const corner = element('button', 'worksheet-corner');
  corner.type = 'button';
  corner.setAttribute('aria-label', app.language.startsWith('zh') ? '选择整张工作表' : 'Select entire worksheet');
  rowHeads.hidden = !headingWidth;
  columnHeads.hidden = !headingHeight;
  corner.hidden = !headingWidth || !headingHeight;
  scroller.tabIndex = 0;
  scroller.setAttribute('role', 'region');
  scroller.setAttribute('aria-label', app.tr('worksheet'));
  scroller.append(surface);
  scaled.append(scroller,columnHeads,rowHeads,corner);
  const traceLayer = element('div','worksheet-trace-lines');
  traceLayer.setAttribute('aria-hidden','true');
  frame.append(scaled,traceLayer);
  return { ...start, frame, scaled, scroller, surface, rowHeads, columnHeads, corner, headingWidth, headingHeight,
    drawingLayer: element('div', 'worksheet-drawings'), drawings:[], traceLayer, tables: [], mergedTables: [], overflow: [], lastX: 0, lastY: 0 };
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
  grid.id = 'worksheet-grid-' + readersId;
  grid.style.setProperty('--worksheet-row-heading-width', rowHeadingWidth + 'px');
  const tabs = element('div', 'worksheet-tabs');
  const formula = element('div', 'worksheet-formula');
  const printTools = element('div', 'worksheet-print-controls');
  const nameBox = input(app.tr('cellAddress'), useR1C1 ? 'R1C1' : 'A1');
  const tableNames:DefinedRange[]=options.sheets.flatMap(sheet=>(sheet.tables??[]).flatMap(table=>{
    const area=sheetRange(table.range);
    if(!area||!table.displayName)return [];
    const first=area.start.row+(table.headerRowCount??1);
    const last=area.end.row-(table.totalsRowShown?table.totalsRowCount??1:0);
    return [{name:table.displayName,sheet:sheet.id,
      start:address(first<=last?{...area.start,row:first}:area.start),
      end:address(first<=last?{...area.end,row:last}:area.end)}];
  }));
  const namedRanges = [...options.definedNames.filter(row=>row.sheet && row.start),...tableNames];
  const nameOccurrences=new Map<string,number>();
  for(const named of namedRanges){
    const key=named.name.toLowerCase();
    nameOccurrences.set(key,(nameOccurrences.get(key)??0)+1);
  }
  const uniqueName=(named:DefinedRange)=>nameOccurrences.get(named.name.toLowerCase())===1;
  function pickName(anchor:HTMLElement, paste=true) {
    if (!namedRanges.length) {
      app.alert(label('工作簿中没有可用的区域名称','There are no named ranges in this workbook'));
      return;
    }
    const items=paste?namedRanges:[...namedRanges].sort((a,b)=>a.name.localeCompare(b.name));
    // Clicking the command can replace the ribbon when the editor loses focus.
    const owner=paste?anchor.getBoundingClientRect():anchor;
    app.popups.menu(owner,items.map(named=>{
      const scope = options.sheets.find(sheet=>sheet.id===named.scope);
      const caption = tableNames.includes(named) ? label('表格','Table') : scope ? label('工作表 '+scope.name,'Worksheet '+scope.name) : label('工作簿','Workbook');
      return {label:!paste && uniqueName(named) ? named.name : named.name+' · '+caption,icon:scope?'sheet':'tag',run:()=>{
        if (entry && !composing && !writing && entry.input.value.startsWith('=')) {
          const control=entry.input;
          const name=scope && scope.id!==entry.sheetId ? "'"+scope.name.replaceAll("'","''")+"'!"+named.name : named.name;
          control.setRangeText(name,control.selectionStart,control.selectionEnd,'end');
          control.focus({preventScroll:true});
          control.dispatchEvent(new InputEvent('input',{bubbles:true}));
          return;
        }
        if (paste && !entry && !composing && !writing) {
          const prefix=scope && scope.id!==current?.sheet.id ? "'"+scope.name.replaceAll("'","''")+"'!" : '';
          startEntry(formulaBar,'='+prefix+named.name);
          return;
        }
        if (named.sheet && named.start && !composing && !writing) locate(named.sheet,named.start,named.end,true);
        focusGrid();
      }};
    }));
  }
  const nameCaption = label('工作簿和工作表名称','Workbook and worksheet names');
  const nameList = button(nameCaption,()=>{
    if (!entry || entry.textOnly || !entry.input.value.startsWith('=')) { pickName(nameList,false); return }
    const draft=entry;
    const open=(name?:string)=>{
      if (entry!==draft || composing || writing || wizardSheet) return;
      insertFunction(undefined,name,draft);
    };
    app.popups.menu(nameList,[
      ...commonFunctions().map(name=>({label:name,icon:'function-square',run:()=>open(name)})),
      {label:label('其他函数…','More functions…'),icon:'ellipsis',run:()=>open()},
    ]);
  },'chevron-down','worksheet-name-list');
  nameList.setAttribute('aria-haspopup','menu');
  nameList.hidden = !namedRanges.length;
  const formulaBar = element('textarea', 'worksheet-formula-input');
  formulaBar.setAttribute('aria-label', app.tr('formulaBar'));
  formulaBar.id = 'worksheet-formula-input-' + readersId;
  const cellInput = element('textarea', 'worksheet-cell-input');
  for (const control of [formulaBar, cellInput]) {
    control.rows = 1;
    control.wrap = 'off';
    control.spellcheck = false;
    control.autocomplete = 'off';
  }
  const mac = navigator.platform.startsWith('Mac');
  const newLineHint = mac ? label('单元格内换行（⌥Return）', 'Insert a line break (⌥Return)')
    : label('单元格内换行（Alt+Enter）', 'Insert a line break (Alt+Enter)');
  if (options.editable) for (const control of [formulaBar, cellInput]) {
    control.setAttribute('aria-keyshortcuts', 'Alt+Enter');
    control.title = newLineHint;
  }
  cellInput.tabIndex = -1;
  const paneHost = element('div', 'worksheet-panes');
  const printViewport = element('div', 'worksheet-print');
  const special = element('div', 'worksheet-special');
  special.hidden = true;
  const wrapper = element('div', 'worksheet');
  const cancel = button(label('取消输入', 'Cancel entry'), () => submitEntry(false), 'x');
  const confirm = button(label('确认输入', 'Commit entry'), () => submitEntry(true), 'check');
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
  const issueButton = button('',()=>options.auditFormula?.('precedents',issueButton),'circle-alert','sheet-calculation-issue');
  const issueCaption = element('span');
  issueButton.append(issueCaption);
  issueButton.hidden = true;
  const insertFx = button('ƒx',()=>insertFunction(),undefined,'sheet-fx');
  insertFx.setAttribute('aria-label',label('插入函数','Insert function'));
  insertFx.setAttribute('aria-keyshortcuts','Shift+F3');
  insertFx.title = label('插入函数','Insert function')+' (Shift+F3)';
  let resultTarget='';
  const resultButton=button(label('显示计算结果','Show result'),()=>{
    resultTarget=resultTarget?'':current?.sheet.id+'!'+address(active);
    updateFormula();
  },'search');
  resultButton.hidden=true;
  resultButton.onpointerdown=event=>event.preventDefault();
  formulaActions.append(issueButton,resultButton);
  if (options.editable) formulaActions.append(insertFx);
  let pickRange: ((range:string)=>void)|undefined;
  let wizardSheet: string|undefined;
  formula.append(nameBox, formulaActions, formulaBar,nameList);
  const assistance = options.editable ? sheetFormulaAssist(formula,grid,formulaBar,options.signal,useR1C1,app.language.startsWith('zh')) : undefined;
  const completion = options.editable ? createSheetFormulaCompletion(app,options.signal,options.sheets,options.definedNames) : undefined;
  let formulaReferences: ReturnType<NonNullable<typeof assistance>['update']> = [];
  let activeReference: FormulaMark | undefined;
  let activeReferenceOperands: ReferenceOperands | undefined;
  let referenceProjection: { axes: {rows:Axis;columns:Axis}; marks: {mark:FormulaMark;visible:SelectionRange}[] } | undefined;

  formula.classList.toggle('worksheet-formula-editing', options.editable);
  const listLabel = app.language.startsWith('zh') ? '显示候选项' : 'Show validation choices';
  const validationList = button(listLabel, () => openValidationChoices(), 'chevron-down', 'sheet-validation-picker');
  validationList.setAttribute('aria-haspopup', 'menu');
  validationList.setAttribute('aria-expanded', 'false');
  validationList.addEventListener('pointerdown', event => { event.preventDefault(); event.stopPropagation() });
  const validationPrompt = element('div', 'sheet-validation-prompt');
  validationPrompt.setAttribute('role', 'note');
  validationList.hidden = validationPrompt.hidden = true;
  const fillHandle = element('div','worksheet-fill-handle');
  fillHandle.setAttribute('aria-hidden','true');
  fillHandle.hidden = true;
  const tableHandle = element('span','worksheet-table-resize');
  const axisInsertion = element('div','worksheet-axis-insertion');
  axisInsertion.setAttribute('aria-hidden','true');
  axisInsertion.hidden = true;
  tableHandle.dataset.hint = label('调整表格范围','Resize table range');
  tableHandle.setAttribute('aria-hidden','true');
  tableHandle.hidden = true;
  let tableResize: TableResize | undefined;
  let activeHeaderTable: string | undefined;
  const fillOptions = button(label('自动填充选项','Auto Fill Options'),() => {
    const current = fillChoice;
    if (!current || !options.fill) return;
    const choices = [
      ['repeat',label('复制单元格','Copy cells'),'copy'],
      ['series',label('以序列方式填充','Fill series'),'list-ordered'],
      ['formats',label('仅填充格式','Fill formatting only'),'paintbrush'],
      ['unformatted',label('不带格式填充','Fill without formatting'),'text'],
    ] as const;
    app.popups.menu(fillOptions, [...choices.map(([mode,caption,icon])=>({ label:caption,icon,checked:current.mode===mode,
      run:()=>{ if (current.mode!==mode) app.act(()=>options.fill?.({...current,mode})) },
    })),{label:label('智能填充','Flash fill'),icon:'wand-sparkles',disabled:!options.smartFill||!!group.size,
      run:()=>options.smartFill?.(current)}]);
  }, 'table-2','worksheet-fill-options');
  fillOptions.append(icon('chevron-down'));
  fillOptions.setAttribute('aria-haspopup','menu');
  fillOptions.hidden = true;
  fillOptions.addEventListener('pointerdown',event => event.stopPropagation());
  const pasteOptions = button(label('粘贴选项','Paste options'),() => {
    const choice = pasteChoice;
    if (!choice) return;
    const choices = {
      all: [label('保留源格式','Keep source formatting'),'clipboard-paste'],
      values: [label('仅数值','Values only'),'clipboard'],
      formulas: [label('仅公式','Formulas only'),'function-square'],
      formats: [label('仅格式','Formats only'),'paintbrush'],
      transpose: [label('转置','Transpose'),'arrow-down-up'],
    } as const;
    app.popups.menu(pasteOptions,choice.modes.map(mode=>({label:choices[mode][0],icon:choices[mode][1],checked:mode===choice.mode,
      run:()=>{ if (mode!==choice.mode) app.act(()=>choice.choose(mode)) },
    })));
  },'clipboard','worksheet-paste-options');
  pasteOptions.append(icon('chevron-down'));
  pasteOptions.setAttribute('aria-haspopup','menu');
  pasteOptions.setAttribute('aria-keyshortcuts','Alt+Shift+ArrowDown');
  pasteOptions.hidden = true;
  pasteOptions.addEventListener('pointerdown',event=>event.stopPropagation());
  const painterOptions=button(label('格式刷选项','Format painter options'),()=>{
    const choice=painterChoice;
    if (!choice) return;
    app.popups.menu(painterOptions,[
      {label:label('连续使用格式刷','Keep format painter active'),icon:'paintbrush',run:()=>app.act(()=>choice.choose('repeat'))},
      {label:label('应用到下方连续区域','Apply to consecutive cells below'),icon:'arrow-down',run:()=>app.act(()=>choice.choose('below'))},
      {label:label('应用到相同内容区域','Apply to matching contents'),icon:'copy',run:()=>app.act(()=>choice.choose('equal'))},
    ]);
  },'paintbrush','worksheet-painter-options');
  painterOptions.append(icon('chevron-down'));
  painterOptions.setAttribute('aria-haspopup','menu');
  painterOptions.hidden=true;
  painterOptions.addEventListener('pointerdown',event=>event.stopPropagation());
  const spokenSelection = element('span', 'worksheet-accessible-headings');
  spokenSelection.setAttribute('role', 'status');
  spokenSelection.setAttribute('aria-atomic', 'true');
  grid.append(paneHost, validationList, validationPrompt, fillHandle, fillOptions, pasteOptions, painterOptions, tableHandle, axisInsertion, spokenSelection);
  if (options.editable) grid.append(cellInput);
  const changeAxis = options.axisCommand;
  const resizeGrip = changeAxis && sheetDimensionDrag(grid, options.signal, app.language, command => app.act(() => changeAxis(command())));
  tabs.setAttribute('role', 'tablist');
  tabs.setAttribute('aria-label', app.tr('worksheet'));
  if (options.finalized) {
    const notice=element('div','worksheet-final');
    notice.setAttribute('role','status');
    notice.append(element('strong','',label('已定稿','Marked as final')),
      element('span','',options.resumeEditing ? label('工作簿当前为只读。','This workbook is read-only.')
        : label('此工作簿只读。进入编辑模式后可取消定稿。','Read-only. Enter edit mode to remove this mark.')));
    const resume=options.resumeEditing;
    if (resume) notice.append(button(label('仍然编辑','Edit anyway'),()=>app.act(resume),undefined,'text-button'));
    wrapper.append(notice);
  }
  wrapper.append(formula, grid, printViewport, special);
  root.append(wrapper);

  const available = options.sheets.map((sheet, index) => ({ sheet, index }))
    .filter(({ sheet }) => sheet.state !== 'hidden' && sheet.state !== 'veryHidden');
  let current = available.find(item => item.index === options.initial) ?? available[0];
  const groupEligible = (sheet: Sheet) => !sheet.kind || sheet.kind === 'worksheet';
  let group = new Set(available.filter(({sheet}) => groupEligible(sheet) && options.group?.sheets.includes(sheet.id)).map(({sheet})=>sheet.id));
  if (group.size<2) group.clear();
  let groupAnchor = current?.index;
  let pivotPresentation = indexSheetPivotPresentation(current?.sheet.pivotPresentation);
  let sparklines = new Map((current?.sheet.sparklines ?? []).map(item => [stringValue(item.targetCell), item]));
  let customViewGuid = '';
  const effectiveView = (): SheetView | undefined => {
    const normal = current?.sheet.view;
    const saved = current?.sheet.customViews?.find(view => view.guid.toUpperCase() === customViewGuid);
    return saved ? omitUndefined({ ...normal, ...saved, zoomScale:saved.scale, pane:saved.pane, topLeftCell:saved.topLeftCell,
      selections: saved.selection ? [saved.selection] : [] }) : normal;
  };
  let anchoredMerges = new Map<string, SheetMerge>();
  let traces = options.traces ?? [];
  // Display formulas changes the view scale of columns, not their stored widths.
  function viewAxes(zoom=1){
    const base=worksheetScreenAxes(screenMetrics,zoom);
    if(!effectiveView()?.showFormulas)return base;
    const {columns}=base;
    return {...base,columns:{...columns,total:columns.total*2,
      offset:(index:number)=>columns.offset(index)*2,
      size:(index:number)=>columns.size(index)*2,at:(x:number)=>columns.at(x/2)}};
  }
  let screenMetrics=worksheetScreen(current?.sheet.layout,current?.sheet.gridTypeface,mac);
  let axes = viewAxes();
  function zoomAnchor(previous:Axis,current:Axis,offset:number){
    if(previous===current||offset<=0)return offset;
    const index=previous.at(offset),size=previous.size(index);
    const progress=size?(offset-previous.offset(index))/size:0;
    return current.offset(index)+progress*current.size(index);
  }
  // The status bar follows the selected table. The worksheet's own
  // header remains on its original row even while that table is active.
  let worksheetFilterRange = sheetRange(current?.sheet.autoFilter?.reference ?? '');
  let active: Address = { row: 1, column: 1 };
  let navigatedWithin: Address | undefined;
  let origin = active;
  let extent = active;
  let supplemental: SelectionRange[] = [];
  let selectedRanges: string[] = [];
  let sortPreview: SelectionRange|undefined;
  let visibleSelection: {sheet:string; source:string; result:string} | undefined;
  let latestSelection: SheetSelection | undefined;
  let spillBlock: { sheet: string; source: string; cells: Set<string> } | undefined;
  let headerSerial = 0;
  let summaryKey = '';
  let summaryTimer: ReturnType<typeof setTimeout> | undefined;
  let summaryRequest: AbortController | undefined;
  let cellDrag: CellDrag | undefined;
  let dragFrame = 0;
  let dragTime = 0;
  let axisDrag: { pointer: number; kind: 'row'|'column'; index: number } | undefined;
  let rangeDrag: (RangePointer & { source: SelectionRange; grabbed: Address;
    destination?: Address; end?: Address; copy: boolean; insert: boolean;
    reorder?: {axis:'row'|'column';before?:number;issue?:string} }) | undefined;
  let closeQuickFormat: (() => void) | undefined;
  let latestFormatKey: string | undefined;
  let drawnSelection: { node: HTMLElement; editor?: ReturnType<typeof installSheetDrawingEditor>;
    chart?:ReturnType<typeof installSheetChartSelection> } | undefined;
  let chartRanges: ChartRanges | undefined;
  let chartRangeDrag: {source:ChartRange; preview:SelectionRange} | undefined;
  let endChartRangeDrag:(()=>void)|undefined;
  let touchSelection = false;
  let touchSelectionDrag:(()=>void)|undefined;
  let hoveredDrawing: HTMLElement | undefined;
  let pendingDrawingFocus: HTMLElement | undefined;
  const drawingActivators = new Map<HTMLElement,() => void>();
  let fillChoice: SheetGestureFill | undefined;
  let pasteChoice: SheetPasteChoice | undefined;
  let painterChoice: PainterChoice | undefined;
  let fillClick: { sheet: string; source: string; time: number } | undefined;
  let fillDrag: (RangePointer & { from: Address; to: Address; target?: Address; shrink: boolean; repeat: boolean }) | undefined;
  let lastSelection = '';
  let lastWindow = '';
  let liveRowHeadingWidth = rowHeadingWidth;
  let rowOutlineWidth = 0;
  let columnOutlineHeight = 0;
  let revealOutlineSummary = false;
  const splitters = mountSheetSplitters(grid,options.signal,label,
    ()=>Boolean(changeAxis && !entry && !writing && !composing && !print && !customViewGuid),changeSplit);
  let windowRequest: AbortController | undefined;
  let printRequest: AbortController | undefined;
  let frame = 0;
  let panes: GridPane[] = [];
  let activePane: GridPane | undefined;
  let initialPanePositions: ReadonlyMap<GridPane, { x: number; y: number }> | undefined;
  let entry: CellDraft | undefined;
  let quietFormulaFocus = false;
  let composing: HTMLTextAreaElement | undefined;
  let point: FormulaPoint | undefined;
  let formulaDrag: FormulaDrag | undefined;
  let writing = false;
  let pendingEntry: Promise<void> | undefined;
  let navigation = 0;
  const showReviews=new Map<string,boolean>();
  function paintReviews(){
    const visible=current && showReviews.get(current.sheet.id);
    reviewBubbles.reset(visible===undefined ? reviewMarks : new Map([...reviewMarks].map(([ref,n])=>[ref,{...n,visible}])));
  }
  function reviewVisibility(toggle=false):boolean{
    if(!current)return false;
    const key=current.sheet.id;
    if(toggle){
      if(showReviews.get(key))showReviews.delete(key);
      else showReviews.set(key,true);
      paintReviews();
    }
    return showReviews.get(key)===true;
  }
  let reviewMarks = new Map<string,SheetReviewHint>();
  let noteObjectName:string|undefined,previousName='';
  const reviewBubbles = mountSheetNoteBubbles(grid,{signal:options.signal,label,locate:locateNote,
    selectObject:name=>{
      if(!noteObjectName)previousName=nameBox.value;
      noteObjectName=name;
      if(document.activeElement!==nameBox)nameBox.value=name??previousName;
    },restoreFocus:()=>focusGrid(),
    commit:(ref,note,box)=>{
      const geometry = noteGeometry(ref);
      const sheet = current?.sheet;
      if (!geometry || !sheet || !changeAxis) return;
      const {x,y,source,sign,zoom} = geometry;
      const nativePoint = (pointX:number,pointY:number) => {
        const columnOffset = axes.columns.offset(source.column)+(pointX-x)*sign/zoom;
        const rowOffset = axes.rows.offset(source.row)+(pointY-y)/zoom;
        const column = axes.columns.at(columnOffset),row = axes.rows.at(rowOffset);
        const encode = (distance:number,start:number,size:number,units:number) =>
          Math.max(0,Math.min(units-1,Math.round((distance-start)/Math.max(1,size)*units)));
        return {column:column-1,row:row-1,columnOffset:encode(columnOffset,axes.columns.offset(column),axes.columns.size(column),1024),
          rowOffset:encode(rowOffset,axes.rows.offset(row),axes.rows.size(row),256)};
      };
      const from = nativePoint(sign>0 ? box.x : box.x+box.width,box.y);
      const to = nativePoint(sign>0 ? box.x+box.width : box.x,box.y+box.height);
      app.act(()=>changeAxis({kind:'sheet.setCommentLayout',sheetId:sheet.id,cell:ref,...optionalField('noteId',note.id),anchor:{from,to}}));
    },
  });
  let conditionalPreview: { sheetId: string; id: string; preset?:SheetConditionalRule; ranges: NonNullable<ReturnType<typeof sheetRange>>[] } | undefined;
  let formatPreview: {sheet:string; ranges:SelectionRange[]; paint:NonNullable<Cell['style']>} | undefined;
  let dismissedPrompt: string | undefined;
  let validationSelection: string | undefined;
  let print = localStorage.getItem(options.storage + ':view') === 'print';
  let printReference: string | undefined;
  const pageBreakKey = options.storage + ':page-breaks';
  let showPageBreaks = localStorage.getItem(pageBreakKey) === 'true';
  const linesKey=options.storage+':page-lines';
  let pageLines=localStorage.getItem(linesKey)==='true';
  let paperLayout=false;
  const pageLayout=button(label('页面布局','Page layout'),()=>changePageBreakView(false,true),'files');
  const layoutCopy=button(label('页面布局','Page layout'),()=>pageLayout.click(),'files');
  const cells = new Map<string, Cell>();
  const differences = new Map<string, CellDifference['kind']>();
  const gridLabel=options.editable?label('普通','Normal'):app.tr('gridView');
  const gridButton = button(gridLabel, () => {
    changePageBreakView(false);
    setPrint(false);
  }, 'table-2');
  const printButton = button(app.tr('printPreview'), () => setPrint(true), 'printer');
  const previewLabel=label('分页预览','Page break preview');
  const breaksButton = button(options.editable?previewLabel:label('分页线', 'Page break lines'), () => changePageBreakView(options.editable||!showPageBreaks), 'separator-horizontal');
  breaksButton.title = previewLabel;
  breaksButton.setAttribute('aria-pressed', String(showPageBreaks));
  const views = element('div', 'page-controls');
  views.classList.add('worksheet-grid-controls');
  const screenGroup=element('div','worksheet-screen-group');
  const viewCopies = element('div','worksheet-view-switches');
  const normalCopy = button(gridLabel, () => gridButton.click(), 'table-2');
  const pageCopy = button(breaksButton.title, () => changePageBreakView(true), 'separator-horizontal');
  const barKey = options.storage + ':formula-bar';
  let showBar = localStorage.getItem(barKey) !== 'false';
  const editBar = button(label('编辑栏','Formula bar'), () => {
    showBar = !showBar;
    localStorage.setItem(barKey,String(showBar));
    editBar.setAttribute('aria-pressed',String(showBar));
    formula.hidden = !showBar || print;
    if (showBar && entry?.input === formulaBar) formulaBar.focus({preventScroll:true});
    schedule();
  }, 'fx');
  editBar.onpointerdown = event=>event.preventDefault();
  editBar.setAttribute('aria-pressed',String(showBar));
  if (options.editable) {
    for(const mode of [gridButton,pageCopy,pageLayout])mode.classList.add('worksheet-view-mode');
    editBar.classList.add('worksheet-view-check');
    viewCopies.append(normalCopy,layoutCopy,breaksButton);
    options.statusTools.append(viewCopies);
    const checks=element('div','worksheet-view-checks');
    checks.append(editBar);
    views.append(gridButton,pageCopy,pageLayout,screenGroup,checks);
  } else views.append(gridButton,printButton,breaksButton);
  function syncViewButtons():void {
    const lines=grid.closest('.document-pane')?.querySelector<HTMLButtonElement>('.document-ribbon [data-office-command-id="Show page breaks"]');
    if(lines){
      lines.disabled=showPageBreaks;
      lines.setAttribute('aria-pressed',String(showPageBreaks||pageLines));
    }
    normalCopy.setAttribute('aria-pressed',String(!print && !showPageBreaks && !paperLayout));
    pageCopy.setAttribute('aria-pressed',String(!print && showPageBreaks));
    editBar.disabled = print;
    for(const b of [pageLayout,layoutCopy]) b.setAttribute('aria-pressed',String(!print&&paperLayout));
    grid.toggleAttribute('data-paper-layout',paperLayout);
    grid.toggleAttribute('data-page-lines',pageLines&&!showPageBreaks&&!paperLayout);
  }
  if (options.companion) {
    const splitView = button(label('工作簿视图', 'Workbook views'), event => event.currentTarget instanceof HTMLElement && app.popups.menu(event.currentTarget, [
      { label: label('打开另一视图','Open another view'), icon: 'panel-right', run: () => options.companion?.('new') },
      { label: label('并排比较工作表','Compare sheets side by side'), icon: 'columns-2',
        disabled: available.length < 2, run: () => options.companion?.('compare') },
      { label:label('同步滚动','Synchronous scrolling'),icon:options.companionControls?.()?.linked()?'check':'arrow-down-up',
        disabled:!options.companionControls?.()?.canLink(),run:()=>options.companionControls?.()?.toggle()},
      { label:label('重置窗口位置','Reset window position'),icon:'align-start-vertical',
        disabled:!options.companionControls?.()?.canLink(),run:()=>options.companionControls?.()?.reset()},
    ]), 'panels-top-left','worksheet-companion-menu');
    splitView.setAttribute('aria-haspopup','menu');
    views.append(splitView);
  }
  toolbar.append(views);
  const entryStatus = element('span', 'worksheet-entry-status');
  let renamingTab=false;
  const traceNavigation = element('div','worksheet-trace-navigation');
  traceNavigation.hidden = true;
  if (options.clearTrace) options.statusTools.append(traceNavigation);
  const cellErrorStatus = element('span','worksheet-cell-error-status');
  cellErrorStatus.setAttribute('role','status');
  cellErrorStatus.hidden = true;
  entryStatus.setAttribute('role', 'status');
  function issueLabel(issue:NonNullable<Cell['calculationIssue']>) {
    const state=calculationDescription(issue,app.language.startsWith('zh'));
    return [state,issue.name,issue.source].filter((v,i,a)=>a.indexOf(v)===i).join(' · ');
  }
  function spokenCellValue(cell:Cell|undefined) {
    const value = cell?.cellImage ? cell.cellImage.alt || label('单元格图片','Cell image') : scalar(cell?.value);
    if (cell?.calculationIssue) return [value,issueLabel(cell.calculationIssue)].filter(Boolean).join(' · ');
    return value || label('空白','Blank');
  }
  const unavailable = Number(options.calculation?.unavailableCount);
  if (unavailable && options.auditFormula) {
    const status = button(label('未重算 '+unavailable,unavailable+' not calculated'),
      ()=>options.auditFormula?.('errors',status),undefined,'worksheet-calculation-status');
    status.dataset.state = 'unavailable';
    status.title = [label('查看受影响的单元格','Show affected cells'),
      options.calculation?.storedCalculationCompleted ? label('文件计算标记为已完成','Stored flag is complete')
        : label('文件计算标记为未完成','Stored flag is incomplete')].join(' · ');
    options.statusTools.prepend(status);
    options.signal.addEventListener('abort',()=>status.remove(),{once:true});
  }
  const manualCalculation = options.calculation?.mode === 'manual';
  const calculationPending = manualCalculation && options.calculation?.calculationCompleted === false;
  const calculationStatus = manualCalculation ? element('span','worksheet-calculation-status',calculationPending
    ? label('待重算','Recalculation pending') : label('手动计算','Manual calculation')) : undefined;
  if (calculationStatus) {
    calculationStatus.dataset.state = calculationPending ? 'pending' : 'manual';
    calculationStatus.setAttribute('role','status');
    if (calculationPending) calculationStatus.dataset.hint = label('工作簿显示上次计算的结果','The workbook shows its last calculated results');
    options.statusTools.prepend(calculationStatus);
  }
  const groupStatus = element('span','worksheet-group-status');
  const groupBadge=element('span','worksheet-group-badge');
  groupBadge.hidden = true;
  views.prepend(groupBadge);
  groupStatus.hidden = true;
  if (options.group) options.statusTools.prepend(groupStatus);
  if (options.editable) options.statusTools.prepend(entryStatus,cellErrorStatus);
  const canSaveViews=!!options.axisCommand&&!options.sheets.some(s=>s.tables?.length);
  function applyCustomView(guid:string){
    if(current&&!print)rememberGrid();
    customViewGuid=guid.toUpperCase();
    const view=options.customViews.find(item=>item.guid.toUpperCase()===customViewGuid);
    if(view)current=available.find(item=>item.index===view.activeSheet)??current;
    if(view){
      const selection=current?.sheet.customViews?.find(item=>item.guid.toUpperCase()===customViewGuid)?.selection;
      const range=sheetRange(selection?.ranges?.[0]??'');
      if(selection?.activeCell)localStorage.setItem(sheetStorage()+':grid',JSON.stringify({
        active:selection.activeCell,...(range?{origin:address(range.start),extent:address(range.end)}:{})}));
    }
    refresh();
  }
  if (options.editable) {
    const manage=button(label('自定义视图','Custom views'),()=>{
      const panel=element('div','menu form-popover sheet-views');
      const list=element('select');
      list.size=6;
      list.setAttribute('aria-label',label('已保存视图','Saved views'));
      list.append(...options.customViews.map(v=>new Option(v.name,v.guid)));
      list.selectedIndex=options.customViews.length?0:-1;
      const run=button(label('显示','Show'),()=>{app.popups.close();applyCustomView(list.value)});
      const remove=button(label('删除','Delete'),()=>app.act(async()=>{
        await options.axisCommand?.({kind:'workbook.deleteCustomView',guid:list.value});
        if(panel.isConnected)app.popups.close();
      }));
      remove.disabled=run.disabled=!options.customViews.length;
      list.ondblclick=()=>run.click();
      const add=button(label('添加','Add'),()=>{
        app.popups.close();
        app.form(manage,[{id:'name',label:label('视图名称','View name'),value:''}],async values=>{
          const name=values.name?.trim();
          if(!current||!name||options.customViews.some(v=>v.name.toLowerCase()===name.toLowerCase()))throw new Error(label('请使用非空且唯一的视图名称','Use a unique, nonempty name'));
          const guid='{'+crypto.randomUUID().toUpperCase()+'}';
          const state=effectiveView();
          const pane=state?.pane;
          const {state:stateName,...position}=pane??{};
          const paneState:import('../engine/xlsxRuntime/spreadsheet/spreadsheetTypes.js').XlsxWorksheetPaneState|undefined=
            stateName==='frozen'||stateName==='frozenSplit'||stateName==='split'?stateName:undefined;
          const captured={guid,scale:Math.max(10,Math.min(400,Math.round(singleScale*100))),
            showGridLines:state?.showGridLines!==false,showRowColumnHeaders:state?.showRowColumnHeaders!==false,
            showDataTypeIcons:state?.showDataTypeIcons!==false,
            showPageBreaks,...optionalField('pane',pane?{...position,...optionalField('state',paneState)}:undefined),...optionalField('topLeftCell',state?.topLeftCell),
            selection:{activeCell:address(active),...optionalField('pane',activePane?.name),ranges:[latestSelection?.range??address(active)]}};
          await options.axisCommand?.({kind:'document.batch',commands:[
            {kind:'workbook.upsertCustomView',name,guid,activeSheet:current.index},
            {kind:'sheet.setCustomViews',sheetId:current.sheet.id,views:[captured],append:true},
          ]});
        });
      });
      const actions=element('div','actions');
      actions.append(add,run,remove,button(app.tr('cancel'),()=>app.popups.close(true)));
      panel.append(element('strong','',manage.getAttribute('aria-label')??''),list,actions);
      app.popups.open(manage,panel);
    },'panels-top-left');
    manage.disabled=!canSaveViews;
    if(!canSaveViews)manage.dataset.hint=label('含结构化表格时不能管理自定义视图','Custom views are unavailable with structured tables');
    screenGroup.append(manage);
  }
  if (options.customViews.length) {
    const selector = element('select', 'worksheet-custom-views');
    selector.setAttribute('aria-label', label('自定义视图', 'Custom views'));
    selector.append(new Option(label('默认视图', 'Default view'), ''),
      ...options.customViews.map(view => new Option(view.name, view.guid.toUpperCase())));
    selector.addEventListener('change',()=>applyCustomView(selector.value));
    selector.disabled=!canSaveViews&&!!options.editable;
    toolbar.append(selector);
  }
  let summaryValues:Fields|undefined;
  const statistics=sheetSelectionSummary(app,options.statusTools,options.storage+':summary-items',options.signal,()=>{
    summaryKey='';
    if(current)summarize(current.sheet.id,selectedRanges);
  });
  const filterStatus = button(label('工作表筛选状态','Worksheet filter status'),()=>showFilterStatus(),undefined,'worksheet-filter-summary');
  filterStatus.setAttribute('aria-haspopup','menu');
  filterStatus.hidden = true;
  if (options.editable) options.statusTools.append(filterStatus);
  function showFilterStatus(): void {
    const sheet = current?.sheet;
    const table=activeStructuredTable()?.table;
    const filter = table?.filter??sheet?.autoFilter;
    const range=sheetRange(filter?.reference??'');
    if (!sheet || !range || !filter?.reference || !changeAxis) return;
    const filtered = filter.columns.filter(column=>column.criteria);
    const permitted = !sheet.protection?.sheet || sheet.protection.autoFilter===false;
    const commands = filtered.map(column=>({kind:'sheet.setAutoFilterColumn' as const,sheetId:sheet.id,...optionalField('reference',filter.reference),
      ...(table?.filter?{tableId:table.id}:{}),
      columnId:column.columnId,criteria:null}));
    app.popups.menu(filterStatus,[
      ...commands.map(command=>{
        const column = columnCaption(range.start.column+command.columnId);
        return {label:label('清除 '+column+' 列筛选','Clear filter in column '+column),icon:'filter-x',disabled:!permitted,
          run:()=>app.act(()=>changeAxis(command))};
      }),
      {label:label('清除全部筛选条件','Clear all filter criteria'),icon:'filter-x',separated:commands.length>0,
        disabled:!permitted || !commands.length,run:()=>app.act(()=>changeAxis({kind:'document.batch',commands}))},
    ],{caption:filterStatus.textContent ?? '',restoreFocus:filterStatus});
  }
  function paintFilterStatus(): void {
    const table=activeStructuredTable()?.table;
    const range=table?.filter ? sheetRange(table.filter.reference ?? '') : worksheetFilterRange;
    filterStatus.hidden = !range || !options.editable || print;
    if (!range || filterStatus.hidden) return;
    const total = range.end.row-range.start.row;
    const visible = axes.rows.visibleSpans(range.start.row+1,range.end.row).reduce((count,span)=>count+span.last-span.first+1,0);
    const caption = label('可见 '+visible+'/'+total+' 行',visible+'/'+total+' visible rows');
    filterStatus.dataset.visible = String(visible);
    filterStatus.dataset.total = String(total);
    filterStatus.textContent = caption;
    filterStatus.setAttribute('aria-label',label('筛选范围 ','Filter range ')+formatRange(range.start,range.end)+' · '+caption);
  }
  const zoomHost = options.editable ? options.statusTools : toolbar;
  let singleScale = 1;
  let gridZoom: HTMLElement | undefined;
  let gridZoomKey: string | undefined;
  function refreshGridZoom(): void {
    const key = sheetStorage() + ':grid-zoom';
    if (key===gridZoomKey) return;
    gridZoomKey = key;
    gridZoom?.remove();
    const zoomSheet=!customViewGuid?current?.sheet:undefined;
    if(zoomSheet)options.zoomEdits?.restore(zoomSheet,key);
    let mounted = false;
    gridZoom = mountZoomControls(app,zoomHost,key,scale=>{
      const pane = mounted && panes.length===1 ? panes[0] : undefined;
      const anchor = pane ? {x:scrollX(pane),y:scrollY(pane)} : undefined;
      const before=axes;
      const frozen=frozenPanes();
      const inView=(axis:Axis,index:number,locked:number,position:number,room:number)=>
        index<=locked || axis.offset(index)>=position+axis.offset(locked+1)-1 && axis.offset(index+1)<=position+room+1;
      // Keep a visible cursor in view without pulling a deliberately scrolled
      // viewport back to an off-screen selection.
      const follow=pane && anchor && scale>singleScale &&
        inView(before.columns,active.column,frozen.column,anchor.x,pane.scroller.clientWidth-pane.headingWidth) &&
        inView(before.rows,active.row,frozen.row,anchor.y,pane.scroller.clientHeight-pane.headingHeight);
      if(pane&&screenMetrics.measure&&scale!==singleScale){
        axes=viewAxes(scale);
        lastWindow='';
        pane.surface.style.inlineSize=axes.columns.total+pane.headingWidth+'px';
        pane.surface.style.blockSize=axes.rows.total+pane.headingHeight+'px';
      }
      singleScale = scale;
      if(mounted&&zoomSheet===current?.sheet&&zoomSheet&&options.editable&&panes.length<2)
        options.zoomEdits?.record(zoomSheet,Math.round(scale*100),key);
      if (panes.length < 2) grid.style.zoom = String(scale);
      grid.style.setProperty('--sheet-axis-zoom',String(scale));
      if (pane && anchor) {
        if(screenMetrics.scale!==1 && !pane.columnHeads.hidden){
          const {height}=worksheetColumnHeading(screenMetrics.scale,scale);
          pane.columnHeads.style.blockSize=pane.corner.style.blockSize=height+'px';
          pane.headingHeight=height+columnOutlineHeight;
          pane.surface.style.blockSize=axes.rows.total+pane.headingHeight+'px';
        }
        fitRowHeadings();
        const x=zoomAnchor(before.columns,axes.columns,anchor.x);
        const y=zoomAnchor(before.rows,axes.rows,anchor.y);
        const keep=(axis:Axis,index:number,locked:number,position:number,room:number)=>
          follow && !inView(axis,index,locked,position,room) ? fitOffset(axis,index,index,locked,room,position) : position;
        movePane(pane,keep(axes.columns,active.column,frozen.column,x,pane.scroller.clientWidth-pane.headingWidth),
          keep(axes.rows,active.row,frozen.row,y,pane.scroller.clientHeight-pane.headingHeight));
      }
      schedule();
    },effectiveView()?.zoomScale || 100,true,worksheetZoomBounds);
    if(options.editable)orderSheetZoom(gridZoom);
    mounted = true;
  }
  function orderSheetZoom(group:HTMLElement){
    const percent=group.querySelector('input[data-zoom]');
    if(percent)group.prepend(percent);
    // The view ribbon already provides a separate 100% action.
    const reset=group.lastElementChild;
    if(reset instanceof HTMLButtonElement)reset.hidden=true;
  }
  const descriptions = {
    topLeft: label('左上窗格缩放','Zoom in upper-left pane'), topRight: label('右上窗格缩放','Zoom in upper-right pane'),
    bottomLeft: label('左下窗格缩放','Zoom in lower-left pane'), bottomRight: label('右下窗格缩放','Zoom in lower-right pane'),
  };
  function showZoom(): void {
    if (gridZoom) gridZoom.hidden = grid.hidden || panes.length > 1;
    for (const pane of panes) if (pane.zoomTools) pane.zoomTools.hidden = grid.hidden || pane !== activePane;
  }
  const preferenceKey = options.storage + ':grid-display';
  let prefs: GridPreferences & {color?:string} = { row: false, column: false, eye: false };
  try {
    const { row, column, eye, color } = readSheetSettings(localStorage.getItem(preferenceKey));
    prefs = { row: row === true, column: column === true, eye: eye === true,
      ...(typeof color === 'string' ? { color } : {}) };
  } catch { /* Use standard colors and grid. */ }
  const displayModes = { row: label('突出当前行', 'Highlight active row'), column: label('突出当前列', 'Highlight active column'),
    eye: label('护眼配色', 'Eye comfort colors') };
  const savedColor=()=>/^#[0-9a-f]{6}$/i.test(prefs.color??'')?prefs.color??defaultHighlight:defaultHighlight;
  const highlight=sheetHighlight(app,savedColor,()=>{
    const both=!(prefs.row||prefs.column);
    prefs.row=prefs.column=both;
    saveColors();
  },color=>{
    prefs.color=color;
    prefs.row=prefs.column=true;
    saveColors();
  });
  const eye=button(label('护眼模式','Eye comfort'),()=>toggleMode('eye'),'eye','worksheet-view-mode');
  if(options.editable)pageLayout.after(eye,highlight.group);
  function toggleMode(key:keyof GridPreferences) {
    prefs[key] = !prefs[key];
    saveColors();
  }
  function saveColors(){
    localStorage.setItem(preferenceKey, JSON.stringify(prefs));
    applyColors();
  }
  function applyColors(): void {
    highlight.main.setAttribute('aria-pressed',String(prefs.row||prefs.column));
    eye.setAttribute('aria-pressed',String(prefs.eye));
    grid.style.setProperty('--worksheet-highlight',savedColor());
    grid.toggleAttribute('data-highlight-row', prefs.row === true);
    grid.toggleAttribute('data-highlight-column', prefs.column === true);
    grid.toggleAttribute('data-eye-comfort', prefs.eye === true);
  }
  applyColors();
  const display = button(label('网格显示和复制', 'Grid display and copy'), event => {
    if (!(event.currentTarget instanceof HTMLElement)) return;
    const anchor = event.currentTarget;
    app.popups.menu(anchor, [
      ...(['row','column','eye'] as const).map(key => {
        const caption = displayModes[key];
        return { label: caption, ...(prefs[key] && {icon:'check'}), run: () => toggleMode(key) };
      }),
      { label:label('定位条件','Go To Special'),icon:'locate',disabled:!selectedRanges.length,run:()=>{},children:[
        {label:label('常量','Constants'),run:()=>selectCellsByCondition('constants')},
        {label:label('公式','Formulas'),run:()=>selectCellsByCondition('formulas')},
        {label:label('空白单元格','Blank cells'),run:()=>selectCellsByCondition('blanks')},
        {label:label('仅选可见单元格','Visible cells only'),run:()=>selectCellsByCondition('visible')},
      ] },
      { label: label('复制可见单元格', 'Copy visible cells'), icon: 'copy', disabled: !visibleCopyRange(), run: () => copySelection(false) },
      { label: label('复制并包含隐藏行列', 'Copy including hidden rows and columns'), icon: 'copy',
        disabled: selectedRanges.length !== 1, run: () => copySelection(true) },
      { label: label('选区统计显示项','Selection statistics settings'),icon:'list-checks',
        run:()=>statistics.menu(anchor) },
    ]);
  }, 'sliders-horizontal', 'worksheet-display');
  display.setAttribute('aria-haspopup', 'menu');
  function mergedSelectionBounds(){
    const {start,end}=selectionBox(origin,extent);
    // A selection can intersect only part of a merged cell (e.g. when
    // entered in the name box). Fit its complete painted bounds without
    // expanding the user's editable selection to unrelated cells.
    const bounds=selectionBox(start,end);
    for(const merge of current?.sheet.merges??[]){
      if(!intersectsSheetMerge(merge,start.row,start.column,end.row,end.column))continue;
      bounds.start.row=Math.min(bounds.start.row,merge.startRow);
      bounds.start.column=Math.min(bounds.start.column,merge.startColumn);
      bounds.end.row=Math.max(bounds.end.row,merge.endRow);
      bounds.end.column=Math.max(bounds.end.column,merge.endColumn);
    }
    return bounds;
  }
  function selectionMagnification(){
    if(!activePane)return 100;
    const {start:first,end:last}=mergedSelectionBounds();
    const frozen=frozenPanes();
    const {frame,scroller,headingWidth,headingHeight}=activePane;
    const box=frame.getBoundingClientRect();
    const width=axes.columns.offset(last.column+1)-Math.max(0,axes.columns.offset(first.column)-axes.columns.offset(frozen.column+1));
    const height=axes.rows.offset(last.row+1)-Math.max(0,axes.rows.offset(first.row)-axes.rows.offset(frozen.row+1));
    const singleHeading=panes.length===1 && !activePane.columnHeads.hidden
      ? worksheetColumnHeading(screenMetrics.scale) : undefined;
    const nominal=singleHeading ? singleHeading.height+columnOutlineHeight : headingHeight;
    const rows=panes.length===1?worksheetFitRows(screenMetrics,first.row,last.row,frozen.row):undefined;
    const columns=panes.length===1?worksheetFitColumns(screenMetrics,first.column,last.column,frozen.column):undefined;
    const display=effectiveView()?.showFormulas?2:1;
    const handle=selectedRanges.length===1&&!sheetRangeAxis(selectionBox(origin,extent))&&options.fill&&writable()&&!currentSpill();
    return worksheetFitScale(scroller,box,(width+headingWidth)*screenMetrics.scale,
      (height+nominal)*screenMetrics.scale,singleHeading?.padding,rows?{
        rows,heading:nominal*screenMetrics.scale,margin:handle?fillMarkSize/2:0,
        ...(columns && {columns:(zoom:number)=>columns(zoom)*display+(singleHeading?
          (worksheetRowHeading(screenMetrics.scale,last.row,zoom)+rowOutlineWidth)*screenMetrics.scale*zoom:0)}),
      }:undefined);
  }
  function fitOffset(axis:Axis,first:number,last:number,frozen:number,available:number,previous=0):number {
    if(first<=frozen)return 0;
    const pin=axis.offset(frozen+1);
    const required=pin+Math.max(0,axis.offset(last+1)-available);
    const edge=axis.at(Math.min(axis.total,required));
    const earliest=axis.offset(edge)<required?edge+1:edge;
    // Zooming a selection already in view preserves the previous origin.
    // Choose the nearest whole cell because CSS zoom rounds physical offsets.
    const original=pin+previous;
    const before=axis.at(Math.min(axis.total,original));
    const nearest=axis.offset(before+1)-original<original-axis.offset(before)?before+1:before;
    return Math.max(0,axis.offset(Math.min(first,Math.max(earliest,nearest)))-pin);
  }
  let nameBoxJump:{pane:GridPane;origin:Address;x:number;y:number;afterX:number;afterY:number}|undefined;
  function beforeFit(pane:GridPane){
    const x=scrollX(pane),y=scrollY(pane);
    const jump=nameBoxJump;
    nameBoxJump=undefined;
    const same=jump&&jump.pane===pane&&jump.origin===origin;
    // An address jump temporarily aligns the target at the edge. When the
    // user fits that very selection, keep as much of the earlier view as
    // possible unless they have since scrolled independently.
    const previousX=same&&jump.afterX===x?jump.x:x;
    const previousY=same&&jump.afterY===y?jump.y:y;
    const {start,end}=selectionBox(origin,extent);
    const frozen=frozenPanes();
    function axisOrigin(axis:Axis,first:number,last:number,pinned:number,room:number,previous:number){
      const pin=axis.offset(pinned+1);
      const leading=Math.max(0,axis.offset(first)-pin);
      // Ranges larger than the starting viewport are read from their
      // leading edge even when the final integer scale leaves extra room.
      return axis.offset(last+1)-leading>room?leading:previous;
    }
    return {
      x:axisOrigin(axes.columns,start.column,end.column,frozen.column,pane.scroller.clientWidth-pane.headingWidth,previousX),
      y:axisOrigin(axes.rows,start.row,end.row,frozen.row,pane.scroller.clientHeight-pane.headingHeight,previousY),
    };
  }
  function setMagnification(value:number, fit=false) {
    const pane=activePane;
    const control=(pane?.zoomTools ?? gridZoom)?.querySelector<HTMLInputElement>('input[data-zoom]');
    if (!pane || !control || print) return;
    const before=axes;
    const previous=fit?beforeFit(pane):undefined;
    control.value=String(fit?selectionMagnification():value);
    control.dispatchEvent(new Event('change'));
    // Standard zoom keeps the viewport origin captured by the status bar.
    if (!previous) return;
    const selectedOrigin=origin,selectedExtent=extent;
    requestAnimationFrame(()=>{
      if (options.signal.aborted||pane!==activePane||origin!==selectedOrigin||extent!==selectedExtent)return;
      const {start:first,end:last}=mergedSelectionBounds();
      const frozen=frozenPanes();
      // Keep the entire selection, with the first cell as its focus. Bring
      // the far edge into view by scrolling the fewest whole rows/columns.
      active=anchorOf(selectionBox(origin,extent).start);
      navigatedWithin=active;
      movePane(pane,
        fitOffset(axes.columns,first.column,last.column,frozen.column,pane.scroller.clientWidth-pane.headingWidth,zoomAnchor(before.columns,axes.columns,previous.x)),
        fitOffset(axes.rows,first.row,last.row,frozen.row,pane.scroller.clientHeight-pane.headingHeight,zoomAnchor(before.rows,axes.rows,previous.y)));
      updateFormula();
      rememberGrid();
      schedule();
    });
  }
  const magnify=button(label('显示比例','Zoom'),()=> {
    const field=(activePane?.zoomTools ?? gridZoom)?.querySelector<HTMLInputElement>('input[data-zoom]');
    if(!field||print)return;
    openSheetZoom(label,parseInt(field.value,10)||100,setMagnification,options.signal);
  },undefined,'worksheet-zoom-open');
  magnify.setAttribute('aria-haspopup','dialog');
  const actualSize=button('100%',()=>setMagnification(100),undefined,'worksheet-zoom-reset');
  if (options.editable) views.append(magnify,actualSize);
  // Fullscreen keeps the sheet tabs and removes the surrounding application chrome.
  const fullScreen = button(label('全屏显示','Full screen'),()=>app.act(async()=>{
    if(document.fullscreenElement===wrapper) await document.exitFullscreen();
    else await wrapper.requestFullscreen();
  }),'maximize','worksheet-fullscreen');
  const exitFullScreen=button(label('关闭全屏显示','Exit full screen'),()=>app.act(()=>document.exitFullscreen()),'minimize','worksheet-exit-fullscreen');
  const statusFullScreen=button(label('全屏显示','Full screen'),()=>fullScreen.click(),'maximize','worksheet-status-fullscreen');
  if(options.editable)options.statusTools.append(statusFullScreen);
  statusFullScreen.setAttribute('aria-pressed','false');
  fullScreen.setAttribute('aria-pressed','false');
  wrapper.addEventListener('fullscreenchange',()=>{
    const active=document.fullscreenElement===wrapper;
    fullScreen.setAttribute('aria-pressed',String(active));
    statusFullScreen.setAttribute('aria-pressed',String(active));
    if(!print&&!grid.hidden)requestAnimationFrame(()=>{if(!options.signal.aborted){schedule();focusGrid()}});
  },{signal:options.signal});
  document.addEventListener('keydown',e=>{
    if(e.key==='Escape'&&document.fullscreenElement===wrapper&&!e.defaultPrevented&&!document.querySelector('dialog[open],.menu')){
      e.preventDefault();void document.exitFullscreen();
    }
  },{signal:options.signal});
  wrapper.append(exitFullScreen);
  if (options.editable) {
    options.statusTools.append(display);
    screenGroup.prepend(fullScreen);
  } else views.append(display,fullScreen);
  const dateSetting = options.storage + ':date-input';
  const savedOrder = localStorage.getItem(dateSetting);
  let dateOrder = sheetDateOrders.find(option => option === savedOrder);
  let dateControl: HTMLButtonElement | undefined;
  if (options.editable) {
    const modes = {
      'year-month-day': label('年 / 月 / 日','Year / month / day'),
      'month-day-year': label('月 / 日 / 年','Month / day / year'),
      'day-month-year': label('日 / 月 / 年','Day / month / year'),
    };
    dateControl = button(label('日期录入格式','Date entry order'), event => event.currentTarget instanceof HTMLElement && app.popups.menu(event.currentTarget, [
      { label: label('按原样录入','Enter as typed'), ...optionalField('icon', dateOrder ? undefined : 'check'), run: () => {
        dateOrder = undefined;
        localStorage.removeItem(dateSetting);
      } },
      ...sheetDateOrders.map(order => ({ label: modes[order], ...(dateOrder === order && {icon:'check'}), run: () => {
        dateOrder = order;
        localStorage.setItem(dateSetting,order);
      } })),
    ]),'calendar-days','worksheet-date-entry');
    dateControl.setAttribute('aria-haspopup','menu');
    options.statusTools.append(dateControl);
  }
  toolbar.append(printTools);

  const tabSizeKey=options.storage+':tab-font-size';
  const tabSize=()=>Number(localStorage.getItem(tabSizeKey))||12;
  function setTabSize(size:number){
    localStorage.setItem(tabSizeKey,String(size));
    for(const tab of tabButtons)tab.style.fontSize=size+'px';
  }
  const tabButtons = available.map(({ sheet, index }) => {
    const icon = sheet.kind === 'chartSheet' ? 'chart-column' : sheet.kind === 'dialogSheet' ? 'panel-top' : sheet.kind === 'macroSheet' ? 'file-code' : undefined;
    const control = button(sheet.name, event => selectTab(index,event), icon, 'worksheet-tab');
    control.setAttribute('role', 'tab');
    control.style.fontSize=tabSize()+'px';
    control.dataset.sheetKind = sheet.kind ?? 'worksheet';
    if (icon) control.setAttribute('aria-description', kindLabel(sheet.kind));
    if (sheet.tabColorRgb && /^[0-9a-f]{8}$/iu.test(sheet.tabColorRgb ?? '')) control.style.setProperty('--sheet-tab-color', '#' + sheet.tabColorRgb.slice(2));
    control.addEventListener('pointerdown', event => {
      if (entry) event.preventDefault();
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
      changeSheet(available[adjacent].index);
      tabButtons[adjacent]?.focus();
    });
    tabs.append(control);
    return control;
  });
  function showGroup(): void {
    if (!options.group) return;
    const members = entry?.groupedSheets ? new Set([entry.sheetId,...entry.groupedSheets]) : group;
    groupStatus.hidden = print || members.size < 2;
    groupBadge.hidden = tabGroup.hidden = groupStatus.hidden;
    if (!groupStatus.hidden) {
      tabGroup.textContent = groupBadge.textContent = label('工作组','Group')+' ('+members.size+')';
      const target = entry?.cell ?? address(active);
      const targets = available.filter(({sheet}) => members.has(sheet.id)).map(({sheet}) => sheet.name+'!'+target).join(', ');
      const caption = label('组表录入 ', 'Grouped entry ') + targets;
      if (groupStatus.textContent!==caption) groupStatus.title = groupStatus.textContent = caption;
    }
  }
  function changeGroup(next: Set<string>): void {
    group = next.size > 1 ? next : new Set<string>();
    options.group?.changed([...group]);
    tabButtons.forEach((tab,i)=>tab.toggleAttribute('data-grouped',group.has(itemAt(available, i).sheet.id)));
    showGroup();
  }
  function selectTab(index: number, event: MouseEvent): void {
    const target = available.find(item=>item.index===index);
    if (!target || composing || writing) return;
    if (options.group && !entry) {
      if (event.shiftKey && groupEligible(target.sheet) && groupAnchor !== undefined) {
        const first = Math.min(index,groupAnchor), last = Math.max(index,groupAnchor);
        changeGroup(new Set(available.filter(item=>item.index>=first && item.index<=last && groupEligible(item.sheet)).map(({sheet})=>sheet.id)));
      } else if ((event.metaKey || event.ctrlKey) && groupEligible(target.sheet)) {
        const next = new Set(group);
        if (current && groupEligible(current.sheet)) next.add(current.sheet.id);
        if (next.has(target.sheet.id)) {
          next.delete(target.sheet.id);
          changeGroup(next);
          if (current?.index === index) {
            const member = available.find(({sheet})=>next.has(sheet.id));
            if (member) changeSheet(member.index);
          }
          return;
        }
        next.add(target.sheet.id);
        groupAnchor = index;
        changeGroup(next);
      } else if (!group.has(target.sheet.id)) {
        groupAnchor = index;
        changeGroup(new Set<string>());
      }
    }
    changeSheet(index);
  }
  const addTab = options.sheetTools ? button(label('新建工作表','New sheet'),
    event=>event.currentTarget instanceof HTMLElement&&options.sheetTools?.(event.currentTarget,undefined,event.shiftKey),'plus','worksheet-new-tab') : undefined;
  if(addTab){
    addTab.dataset.hint=label('新建工作表 · 右键指定名称','New worksheet · Right-click to specify a name');
    addTab.oncontextmenu=event=>{event.preventDefault();if(!addTab.disabled)options.sheetTools?.(addTab,undefined,true)};
  }
  if (addTab) addTab.disabled=!options.tabCommands;
  const tabStrip = worksheetTabStrip(app,tabs,{
    tabs:available.map(({index},i)=>({control:itemAt(tabButtons, i),index})),
    choose:index=>{ if (!writing && !composing) changeSheet(index) },
    ...optionalField('add', addTab),storage:options.storage+':tab-strip',signal:options.signal,gridId:grid.id,
    scroll:x=>{
      if (!activePane || grid.hidden) return;
      const {physical,logical} = scrollLimits(activePane,'column');
      movePane(activePane,remapSheetScroll(x,physical,logical),scrollY(activePane));
      schedule();
    },
  });
  const tabGroup=element('span','worksheet-group-badge');
  tabGroup.hidden=true;
  tabStrip.root.prepend(tabGroup);
  wrapper.append(tabStrip.root);
  if (options.tabCommands) worksheetTabInteractions(app, tabs, available.map(({sheet,index}, i) => ({
    control:itemAt(tabButtons, i), id:sheet.id, name:sheet.name, index,
  })), options.tabCommands, options.signal,options.sheets,active=>{
    renamingTab=active;
    updateFormula();
  });
  const sheetStorage = () => options.storage + ':' + current?.sheet.id + (customViewGuid ? ':' + customViewGuid : '');
  const rtl = () => effectiveView()?.rightToLeft === true;
  function scrollLimits(pane:GridPane,axis:'column'|'row'): {physical:number;logical:number} {
    const node = pane.scroller;
    const size = axis==='column' ? node.clientWidth : node.clientHeight;
    const extent = axis==='column' ? node.scrollWidth : node.scrollHeight;
    const total = axis==='column' ? axes.columns.total+pane.headingWidth : axes.rows.total+pane.headingHeight;
    const logical = Math.max(0,total-size);
    // Chromium caps CSS layout sizes. The native track still needs to reach the last logical coordinate.
    const native = Math.max(0,extent-size);
    const physical = Math.abs(native-logical)<=1 ? logical : native;
    return {physical,logical};
  }
  const physicalScrollX = (pane:GridPane) => Math.abs(pane.scroller.scrollLeft);
  function scrollX(pane:GridPane): number {
    const offset = physicalScrollX(pane);
    if (offset<=directScrollLimit) return offset;
    const {physical,logical} = scrollLimits(pane,'column');
    return remapSheetScroll(offset,physical,logical);
  }
  function scrollY(pane:GridPane): number {
    const offset = pane.scroller.scrollTop;
    if (offset<=directScrollLimit) return offset;
    const {physical,logical} = scrollLimits(pane,'row');
    return remapSheetScroll(offset,physical,logical);
  }
  function physicalOffset(pane:GridPane,axis:'column'|'row',offset:number): number {
    if (offset<=directScrollLimit) return Math.max(0,offset);
    const {physical,logical} = scrollLimits(pane,axis);
    return remapSheetScroll(offset,logical,physical);
  }
  const moveX = (pane:GridPane,offset:number) => { pane.scroller.scrollLeft = (rtl()?-1:1)*physicalOffset(pane,'column',offset) };
  const moveY = (pane:GridPane,offset:number) => { pane.scroller.scrollTop = physicalOffset(pane,'row',offset) };
  const paneAt = (node: EventTarget | null) => node instanceof Node && panes.find(pane => pane.scroller.contains(node)) || undefined;
  function movePane(pane: GridPane, x: number, y: number): void {
    if (scrollX(pane) !== x) moveX(pane, x);
    if (scrollY(pane) !== y) moveY(pane,y);
    const currentX = scrollX(pane);
    const currentY = scrollY(pane);
    const changedX = currentX !== pane.lastX;
    const changedY = currentY !== pane.lastY;
    pane.lastX = currentX;
    pane.lastY = currentY;
    if (changedX || changedY) positionTables(pane);
    // Only send the changed axis. Scroll events from a synchronized pane may arrive after another gesture.
    for (const neighbor of panes) {
      if (neighbor === pane) continue;
      const syncX = changedX && neighbor.columnBand === pane.columnBand;
      const syncY = changedY && neighbor.rowBand === pane.rowBand;
      if (syncX) {
        moveX(neighbor, currentX);
        neighbor.lastX = scrollX(neighbor);
      }
      if (syncY) {
        moveY(neighbor,currentY);
        neighbor.lastY = scrollY(neighbor);
      }
      if (syncX || syncY) positionTables(neighbor);
    }
  }

  function mergeAt({ row, column }: Address): SheetMerge | undefined {
    return current?.sheet.merges?.find(merge => intersectsSheetMerge(merge, row, column, row, column));
  }
  function anchorOf(target: Address): Address {
    const merge = mergeAt(target);
    return merge ? { row: merge.startRow, column: merge.startColumn } : target;
  }
  function selectable(point: Address) {
    const protection=current?.sheet.protection;
    if (!protection?.sheet || !protection.selectLockedCells && !protection.selectUnlockedCells) return true;
    const locked = cells.get(address(anchorOf(point)))?.style?.locked !== false;
    return !(locked ? protection.selectLockedCells : protection.selectUnlockedCells);
  }
  function writable() {
    const spill = currentSpill();
    return options.editable && selectable(active) && !pivotOwner(active) && (!spill || spill.anchor === address(active)) && sheetCellWritable(current?.sheet.protection?.sheet === true, current?.sheet.protectedRanges ?? [],
      active.row, active.column, cells.get(address(active))?.style?.locked !== false);
  }
  function pivotOwner(position:Address) {
    return current?.sheet.pivotReports?.find(report=>{
      const bounds=report.reference && sheetRange(report.reference);
      if(bounds&&report.localQuery&&report.pageField!=null&&position.row===bounds.start.row-2&&
         position.column>=bounds.start.column&&position.column<=bounds.start.column+1)return true;
      return bounds && selectionContains(bounds,position.row,position.column);
    });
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
    const cells = isList(result.cells) ? result.cells.filter(value => typeof value === 'string') : [];
    const blocker=object(result.blocker);
    if(blocker.kind==='worksheet-boundary'){
      const detail=source+' → '+blocker.edge+' · '+blocker.overflowRows+' '+label('行','row(s)')+' / '+blocker.overflowColumns+' '+label('列','column(s)');
      app.alert(label('溢出超出工作表边界','Spill crosses the worksheet boundary')+' · '+detail);
    }else if(blocker.range){
      app.alert(label('溢出区域被占用','Occupied spill range')+' · '+blocker.range);
    }
    spillBlock = { sheet, source, cells: new Set(cells) };
    markSpillBlockers();
  }
  function markFormulaReference(node: HTMLTableCellElement): void {
    const row = Number(node.dataset.row), column = Number(node.dataset.column);
    const merge = anchoredMerges.get(node.dataset.cell ?? '');
    const marks = (referenceProjection?.marks ?? []).flatMap(({mark,visible})=>{
      const intersects = merge ? intersectsSheetMerge(merge,visible.start.row,visible.start.column,visible.end.row,visible.end.column)
        : selectionContains(visible,row,column);
      return intersects ? [{mark,widths:rangeEdgeWidths(node,row,column,visible)}] : [];
    });
    const primary = marks.find(({mark})=>mark===activeReference) ?? marks.find(({widths})=>widths.includes('2px')) ?? marks[0];
    const secondary = node.querySelector('.worksheet-reference-overlaps');
    node.toggleAttribute('data-active-reference',Boolean(primary && primary.mark===activeReference));
    showReferenceControls(node,primary && primary.mark===activeReference ? primary.widths : '',row,column);
    if (!primary) {
      delete node.dataset.sheetReferenceColor;
      node.style.removeProperty('--sheet-reference-widths');
      secondary?.remove();
      return;
    }
    node.dataset.sheetReferenceColor = String(primary.mark.index);
    node.style.setProperty('--sheet-reference-widths',primary.widths);
    const seen = new Set([primary.mark.index+' '+primary.widths]);
    const others = marks.flatMap(({mark,widths})=>{
      const key = mark.index+' '+widths;
      if (seen.has(key) || !widths.includes('2px')) return [];
      seen.add(key);
      const layer = element('span','worksheet-secondary-reference');
      layer.dataset.sheetReferenceColor = String(mark.index);
      layer.style.borderWidth = widths;
      return [layer];
    });
    if (!others.length) { secondary?.remove(); return }
    const container = secondary ?? element('span','worksheet-reference-overlaps');
    container.setAttribute('aria-hidden','true');
    container.replaceChildren(...others);
    if (!secondary) node.append(container);
  }
  function showReferenceControls(node: HTMLTableCellElement, widths: string, row: number, column: number): void {
    node.querySelector('.worksheet-reference-controls')?.remove();
    if (!widths.includes('2px') || !activeReference || !activeReferenceOperands) return;
    const [top,right,bottom,left] = widths.split(' ').map(width=>width==='2px');
    const first = rtl() ? right : left, last = rtl() ? left : right;
    const frame = element('span','worksheet-reference-controls');
    frame.setAttribute('aria-hidden','true');
    for (const [edge,visible] of [['top',top],['bottom',bottom],['first',first],['last',last]] as const) {
      if (!visible) continue;
      const line = element('span','worksheet-reference-hit worksheet-reference-edge');
      line.dataset.edge = edge;
      frame.append(line);
    }
    const grip = (vertical?: 'start'|'end',horizontal?: 'start'|'end')=>{
      const handle = element('span','worksheet-reference-hit worksheet-reference-grip');
      handle.dataset.vertical = vertical ?? 'center';
      handle.dataset.horizontal = horizontal ?? 'center';
      frame.append(handle);
    };
    if (top && first) grip('start','start');
    if (top && last) grip('start','end');
    if (bottom && first) grip('end','start');
    if (bottom && last) grip('end','end');
    const {start,end} = activeReference.area;
    if (!first && !last && column===axes.columns.at(axes.columns.offset(Math.floor((start.column+end.column)/2)))) {
      if (top) grip('start');
      if (bottom) grip('end');
    }
    if (!top && !bottom && row===axes.rows.at(axes.rows.offset(Math.floor((start.row+end.row)/2)))) {
      if (first) grip(undefined,'start');
      if (last) grip(undefined,'end');
    }
    node.append(frame);
  }
  function rangeEdgeWidths(node: HTMLTableCellElement, row: number, column: number, { start, end }: SelectionRange): string {
    const merge = anchoredMerges.get(node.dataset.cell ?? '');
    const edges = [row <= start.row, (merge?.endColumn ?? column) >= end.column,
      (merge?.endRow ?? row) >= end.row, column <= start.column];
    if (rtl()) [edges[1], edges[3]] = [itemAt(edges, 3), itemAt(edges, 1)];
    return edges.map(edge => edge ? '2px' : '0').join(' ');
  }
  let paintSource: SheetFormatPainter | undefined;
  type CameraDrop = (target:Pick<SheetSelection,'sheet'|'row'|'column'>,source:string)=>Promise<void>;
  let cameraPlacement: {sheet:string;name:string;range:string;drop:CameraDrop;controller:AbortController} | undefined;
  function cancelCameraPlacement() {
    if (!cameraPlacement) return;
    cameraPlacement.controller.abort();
    cameraPlacement=undefined;
    delete grid.dataset.cameraPlacement;
    refreshClipboard();
    positionFillHandle(extent);
  }
  function beginCameraPlacement(selection:SheetSelection,control:HTMLElement,drop:CameraDrop) {
    if (cameraPlacement) { cancelCameraPlacement(); return }
    if (!current || current.sheet.id!==selection.sheet || !options.editable || current.sheet.protection?.sheet ||
        (selection.ranges?.length ?? 1)!==1 || print || entry || writing || composing) return;
    if (options.painter?.active()) options.painter.cancel();
    closeQuickFormat?.();
    const controller=new AbortController();
    const signal=AbortSignal.any([controller.signal,options.signal]);
    cameraPlacement={sheet:selection.sheet,name:current.sheet.name,range:selection.range,drop,controller};
    grid.dataset.cameraPlacement='true';
    refreshClipboard();
    positionFillHandle(extent);
    focusGrid();
    document.addEventListener('pointerdown',event=>{
      const target=event.target;
      if (!(target instanceof Node) || (!grid.contains(target) && !tabs.contains(target) && !control.contains(target))) cancelCameraPlacement();
    },{capture:true,signal});
    document.addEventListener('keydown',event=>{
      if (event.key==='Escape') {
        event.preventDefault();
        event.stopPropagation();
        cancelCameraPlacement();
      } else if (!['Shift','Control','Alt','Meta'].includes(event.key)) cancelCameraPlacement();
    },{capture:true,signal});
  }
  function refreshClipboard(): void {
    const copy = options.clipboardSource?.();
    const range = !cameraPlacement && copy?.sheet === current?.sheet.id ? copy?.range : undefined;
    const camera = cameraPlacement && cameraPlacement.sheet===current?.sheet.id ? sheetRange(cameraPlacement.range) : undefined;
    const painted = paintSource && paintSource.sheetId===current?.sheet.id ? sheetRange(paintSource.range) : undefined;
    function outline(cell: HTMLTableCellElement, box: SelectionRange | undefined, css:string) {
      const old = cell.querySelector<HTMLElement>('.'+css);
      const row = Number(cell.dataset.row), column = Number(cell.dataset.column);
      const merge = anchoredMerges.get(cell.dataset.cell ?? '');
      const inside = box && (merge ? intersectsSheetMerge(merge,box.start.row,box.start.column,box.end.row,box.end.column)
        : selectionContains(box,row,column));
      const widths = inside ? rangeEdgeWidths(cell,row,column,box) : '';
      if (!widths.includes('2px')) { old?.remove(); return }
      const line = old ?? element('span',css);
      line.style.borderWidth = widths;
      if (!old) {
        line.setAttribute('aria-hidden','true');
        cell.append(line);
      }
      return line;
    }
    for (const cell of grid.querySelectorAll<HTMLTableCellElement>('td[data-cell]')) {
      const line = outline(cell,range,'worksheet-copy-outline');
      if (line) line.dataset.sheetCopy = copy?.cut ? 'cut' : 'copy';
      outline(cell,painted,'worksheet-paint-source');
      outline(cell,camera,'worksheet-camera-source');
    }
  }
  function refreshFormulaAssistance(): void {
    completion?.update(entry && !entry.textOnly && !composing && !writing && !point ? entry.input : undefined,
      entry && { ...entry.selection.active,sheetId:entry.sheetId });
    const source = entry && available.find(item => item.sheet.id === entry?.sheetId)?.sheet.name;
    const next = assistance?.update(Boolean(entry && !entry.textOnly && !composing),
      current?.sheet.name, entry?.selection.active ?? active, source) ?? [];
    const control = entry?.input;
    const adjusted = control && document.activeElement===control && next.find(mark=>
      control.selectionStart>=mark.start && control.selectionEnd<=mark.end) || undefined;
    if (next === formulaReferences && adjusted === activeReference && referenceProjection?.axes===axes) return;
    if (next !== formulaReferences || referenceProjection?.axes!==axes) {
      referenceProjection = { axes, marks:next.flatMap(mark=>{
        const {start,end} = mark.area;
        const first = {row:axes.rows.at(axes.rows.offset(start.row)),column:axes.columns.at(axes.columns.offset(start.column))};
        const last = {row:axes.rows.at(Math.max(0,axes.rows.offset(end.row+1)-.01)),column:axes.columns.at(Math.max(0,axes.columns.offset(end.column+1)-.01))};
        return first.row>last.row || first.column>last.column ? [] : [{mark,visible:selectionBox(first,last)}];
      }) };
    }
    formulaReferences = next;
    activeReference = adjusted;
    activeReferenceOperands = adjusted && entry ? referenceOperands(adjusted,entry) : undefined;
    for (const pane of panes) {
      for (const cell of pane.surface.querySelectorAll<HTMLTableCellElement>('td[data-cell]')) markFormulaReference(cell);
    }
    assistance?.position();
  }
  let peers: SheetParticipant[] = [];
  function paintEmptyPivots(){
    for(const old of grid.querySelectorAll('.sheet-query-placeholder'))old.remove();
    if(print||!current)return;
    for(const report of current.sheet.pivotReports??[]){
      if(!report.localQuery||report.rowField!=null||report.columnField!=null||report.valueField!=null)continue;
      const bounds=report.reference&&sheetRange(report.reference);
      if(!bounds)continue;
      for(const pane of panes){
        const origin=pane.surface.querySelector<HTMLElement>('td[data-cell="'+address(bounds.start)+'"]');
        if(!origin)continue;
        const frame=element('div','sheet-query-placeholder');
        const box=origin.getBoundingClientRect(),base=pane.surface.getBoundingClientRect();
        const scale=base.width/Math.max(pane.surface.offsetWidth,1);
        if(!scale)continue;
        frame.style.left=(box.left-base.left)/scale+'px';
        frame.style.top=(box.top-base.top)/scale+'px';
        frame.style.width=(axes.columns.offset(bounds.end.column+1)-axes.columns.offset(bounds.start.column))+'px';
        frame.style.height=(axes.rows.offset(bounds.end.row+1)-axes.rows.offset(bounds.start.row))+'px';
        frame.append(element('strong','',report.name),element('span','',label('若要生成报表，请从“数据透视表字段列表”中选择字段。',
          'Select fields in the PivotTable field list to build a report.')),icon('table-properties'));
        pane.surface.append(frame);
      }
    }
  }
  function paintPeers(): void {
    for (const frame of grid.querySelectorAll('.worksheet-peer-selection,.worksheet-peer-name')) frame.remove();
    if (print || !current) return;
    const visible = peers.filter(peer => peer.sheet === current?.sheet.id);
    if (!visible.length) return;
    const tagged = new Set<number>();
    const root = grid.getBoundingClientRect();
    const scale = root.width / Math.max(1,grid.clientWidth);
    const names: DOMRect[] = [];
    for (const pane of panes) for (const node of pane.surface.querySelectorAll<HTMLTableCellElement>('td[data-cell]')) {
      const row = Number(node.dataset.row), column = Number(node.dataset.column);
      const merge = anchoredMerges.get(node.dataset.cell ?? '');
      for (const peer of visible) {
        const { start, end } = peer;
        if (row > end.row || column > end.column || (merge?.endRow ?? row) < start.row || (merge?.endColumn ?? column) < start.column) continue;
        const edge = rangeEdgeWidths(node, row, column, { sheet: peer.sheet, start, end });
        if (!edge.includes('2px') && tagged.has(peer.color)) continue;
        const frame = element('span', 'worksheet-peer-selection');
        frame.setAttribute('aria-hidden', 'true');
        frame.style.borderWidth = edge;
        const color = 'hsl(' + ((peer.color * 137 + 263) % 360) + ' 78% 37%)';
        frame.style.color = color;
        if (!tagged.has(peer.color)) {
          const bounds = node.getBoundingClientRect(), view = pane.scroller.getBoundingClientRect();
          if (bounds.bottom > view.top + pane.headingHeight*scale && bounds.top < view.bottom
            && bounds.right > view.left && bounds.left < view.right) {
            // Grid cells clip overflow. Keep the name outside the cell and inside its pane.
            const tag = element('span', 'worksheet-peer-name', peer.name);
            tag.dataset.peerName = peer.name;
            tag.style.backgroundColor = color;
            tag.style.zoom = String(1/scale);
            grid.append(tag);
            const size = tag.getBoundingClientRect();
            const x = Math.max(view.left,Math.min(view.right-size.width,rtl() ? bounds.right-size.width : bounds.left));
            let y = Math.max(view.top, bounds.top-size.height);
            for (const other of names) {
              if (x < other.right && x+size.width > other.left && y < other.bottom && y+size.height > other.top) {
                y = other.top-size.height >= view.top ? other.top-size.height : other.bottom;
              }
            }
            tag.style.left = x-root.left+'px';
            tag.style.top = y-root.top+'px';
            names.push(tag.getBoundingClientRect());
            tagged.add(peer.color);
          }
        }
        node.append(frame);
      }
    }
  }
  function numericText(cell:Cell):boolean {
    return cell.textKind==='text'&&!cell.formula&&!cell.richText&&cell.style?.numberFormat!=='@'&&
      /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/iu.test(scalar(cell.value));
  }
  function editableText(cell:Cell|undefined):string {
    if(cell?.cellImage && !cell.formula)return '';
    const raw=cell?.formulaBarValue??scalar(cell?.value);
    const date=cell?.temporal?.value;
    if (!cell?.formula && cell?.textKind==='number' && cell.temporal && date && 'hour' in date &&
        ['calendar','time','excel1900LeapDay'].includes(cell.temporal.kind)) {
      const pair=(n:number)=>String(n).padStart(2,'0');
      const calendar='year' in date ? date.year+'/'+date.month+'/'+date.day : '';
      const time=[date.hour,date.minute,date.second].map(pair).join(':');
      const millis=Math.round((date.nanosecond??0)/1e6);
      const fraction=millis>0 && millis<1000 ? '.'+String(millis).padStart(3,'0').replace(/0+$/u,'') : '';
      if(cell.temporal.kind==='time' && (cell.temporal.serial??1)<1)return time+fraction;
      return calendar+((time!=='00:00:00'||fraction||cell.temporal.kind==='time')?' '+time+fraction:'');
    }
    if(!cell||cell.formula||cell.textKind==='string'||!cell.style?.numberFormat?.match(/^[0#,.]+%/u))return raw;
    // Move the decimal point in the original numeric text, preserving all round-trip digits.
    const match=/^(-?)(\d+)(?:\.(\d+))?(?:e([+-]?\d+))?$/iu.exec(String(cell.rawValue??raw));
    if(!match)return raw;
    const digits=itemAt(match,2)+(match[3]??''),point=itemAt(match,2).length+Number(match[4]??0)+2;
    const value=point<=0?'0.'+'0'.repeat(-point)+digits:point>=digits.length?digits.padEnd(point,'0'):
      digits.slice(0,point)+'.'+digits.slice(point);
    return match[1]+value.replace(/^0+(?=\d)/u,'')+'%';
  }
  function selectedMerge(rectangles:readonly SelectionRange[]){
    const currentMerge=rectangles.length===1?mergeAt(active):undefined;
    if(!currentMerge)return;
    const {start,end}=itemAt(rectangles, 0);
    return start.row>=currentMerge.startRow&&start.column>=currentMerge.startColumn&&
      end.row<=currentMerge.endRow&&end.column<=currentMerge.endColumn?currentMerge:undefined;
  }
  function highlightHeadings(rectangles:readonly SelectionRange[],exactMerge:SheetMerge|undefined){
    const highlighted=sortPreview?[sortPreview]:rectangles;
    for (const pane of panes) {
      pane.frame.toggleAttribute('data-active-pane', pane === activePane);
      pane.corner.setAttribute('aria-pressed', String(selectedRanges.length === 1 && selectedRanges[0] === 'A1:XFD1048576'));
      for (const heading of pane.rowHeads.children) {
        const row = Number(heading.getAttribute('data-index'));
        heading.toggleAttribute('data-active-heading', exactMerge?row>=exactMerge.startRow&&row<=exactMerge.endRow:row===active.row);
        heading.toggleAttribute('data-selected-heading', highlighted.some(({ start, end }) =>
          row >= start.row && row <= end.row && start.column === 1 && end.column === sheetLimits.columns));
      }
      for (const heading of pane.columnHeads.children) {
        const column = Number(heading.getAttribute('data-index'));
        heading.toggleAttribute('data-active-heading', exactMerge?column>=exactMerge.startColumn&&column<=exactMerge.endColumn:column===active.column);
        heading.toggleAttribute('data-selected-heading', highlighted.some(({ start, end }) =>
          column >= start.column && column <= end.column && start.row === 1 && end.row === sheetLimits.rows));
      }
    }
  }
  function updateFormula(): void {
    const id = address(active);
    const spill = currentSpill();
    const spillRange = spill && !spill.blocked ? sheetRange(spill.range) : undefined;
    const priorSpill = Boolean(grid.dataset.spillRange);
    if (spill && spillRange) grid.dataset.spillRange = spill.range;
    else delete grid.dataset.spillRange;
    spillOwner.hidden = !spill || spill.anchor === id;
    spillError.hidden = !spill?.blocked || spill.anchor !== id;
    if (spillBlock && (spillBlock.source !== id || spillBlock.sheet !== current?.sheet.id)) spillBlock = undefined;
    const primary = selectionBox(origin,extent);
    const rectangles = selectionAreas();
    const { start:from, end:to } = rectangles.length === 1 ? itemAt(rectangles, 0) : primary;
    const range = formatRange(from, to);
    selectedRanges = rectangles.map(({ start, end }) => formatRange(start, end));
    if (pickRange && current) {
      const prefix = current.sheet.id===wizardSheet ? '' : "'"+current.sheet.name.replaceAll("'","''")+"'!";
      pickRange(prefix+range);
    }
    if (visibleSelection && !activeVisibleRange()) visibleSelection = undefined;
    const exactMerge=selectedMerge(rectangles);
    const matchingTable=rectangles.length===1 && !useR1C1 && current?.sheet.tables?.find(table=>table.range===range);
    const matchingName=rectangles.length===1&&!useR1C1&&namedRanges.find(named=>uniqueName(named)&&
      named.sheet===current?.sheet.id&&named.start===address(from)&&(named.end??named.start)===address(to));
    const editingFunction=entry?.input.value.startsWith('=') && !entry.textOnly;
    nameBox.readOnly=Boolean(editingFunction);
    nameList.hidden=!editingFunction&&!namedRanges.length;
    nameList.setAttribute('aria-label',editingFunction?label('最近使用的函数','Recently used functions'):nameCaption);
    nameList.disabled=Boolean(writing||composing||wizardSheet);
    const canPaste=Boolean(editingFunction&&namedRanges.length&&!writing&&!composing);
    grid.toggleAttribute('data-name-paste',canPaste);
    const paste=grid.closest('.document-pane')?.querySelector<HTMLButtonElement>('.sheet-ribbon [data-office-command-id="Use a name"]');
    if(paste)paste.disabled=!canPaste;
    if (document.activeElement !== nameBox) nameBox.value = editingFunction && entry
      ? entry.autoSumName??commonFunctions()[0]??'SUM'
      : entry && entry.sheetId !== current?.sheet.id
      ? showSourceAddress(entry) : exactMerge || navigatedWithin === active ? (useR1C1 ? r1c1Address(active) : id) : useR1C1 ? rectangles.map(({start,end})=>{
      const first = r1c1Address(start), last = r1c1Address(end);
      return first===last ? first : first+':'+last;
    }).join(',') : matchingName?matchingName.name:matchingTable?matchingTable.displayName:selectedRanges.join(',');
    const sourceCell=entry && entry.sheetId!==current?.sheet.id ? showSourceAddress(entry):'';
    nameBox.setAttribute('aria-description',sourceCell||selectedRanges.join(','));
    nameBox.title=sourceCell;
    if(noteObjectName&&!entry&&document.activeElement!==nameBox)nameBox.value=noteObjectName;
    const cell = cells.get(id);
    if(resultTarget!==current?.sheet.id+'!'+id||entry||!cell?.formula)resultTarget='';
    resultButton.hidden=!!entry||!!drawnSelection;
    resultButton.disabled=!cell?.formula;
    cancel.hidden=confirm.hidden=!entry;
    const rows=entry?.input.value.split('\n',5).length??1;
    const peek=rows>1&&!formula.hasAttribute('data-expanded');
    if(peek)formula.style.setProperty('--worksheet-draft-height',11+16*rows+'px');
    else formula.style.removeProperty('--worksheet-draft-height');
    formula.toggleAttribute('data-multiline-draft',peek);
    resultButton.setAttribute('aria-pressed',String(!!resultTarget));
    resultButton.title=resultTarget?label('显示公式','Show formula'):label('显示计算结果','Show result');
    resultButton.setAttribute('aria-label',resultButton.title);
    const error = cell?.textKind==='error' && !cell.cellImage ? scalar(cell.value) : '';
    cellErrorStatus.hidden = !error || print;
    if (error && !print) {
      const caption = label('错误 ','Error ')+id+' · '+error;
      if (cellErrorStatus.textContent!==caption) cellErrorStatus.textContent = caption;
    }
    formulaBar.setAttribute('aria-description',entry && entry.sheetId!==current?.sheet.id
      ? showSourceAddress(entry) : [current?.sheet.name,useR1C1 ? r1c1Address(active) : id,...describeCell(active,cell)].filter(Boolean).join(' · '));
    if (!entry) {
      const value=editableText(cell);
      formulaBar.value=resultTarget?scalar(cell?.value):cell?.formula?showFormula(value,active):
        cell&&numericText(cell)?"'"+value:value;
    }
    formulaBar.readOnly = !!resultTarget || Boolean(drawnSelection) || writing || !(entry?.writable ?? writable());
    formulaBar.title = resultTarget?label('计算结果（只读）','Result (read only)'):formulaBar.readOnly && options.editable
      ? spill && spill.anchor !== id ? label('此格由溢出公式 ' + spill.anchor + ' 生成', 'Result of spill formula ' + spill.anchor)
        : pivotOwner(active) ? label('请通过透视表工具编辑此区域','Use the PivotTable tools to edit this area')
          : label('工作表受保护，当前格不可编辑', 'This cell is locked by worksheet protection') : options.editable ? newLineHint : '';
    confirm.disabled = cancel.disabled = !entry || writing;
    insertFx.disabled = formulaBar.readOnly || !!entry || !!wizardSheet;
    issueButton.hidden = !cell?.calculationIssue || !!entry;
    if (cell?.calculationIssue && !entry) {
      const hint=issueLabel(cell.calculationIssue);
      issueButton.dataset.hint=issueButton.title=hint;
      issueButton.setAttribute('aria-label',hint);
      issueButton.dataset.state=cell.calculationIssue.state;
      issueCaption.textContent=hint.slice(0,hint.lastIndexOf(' · '));
    }
    cellInput.readOnly = !resultTarget&&formulaBar.readOnly;
    for (const control of [formulaBar,cellInput]) {
      if (entry?.formulaIssue) control.setAttribute('aria-invalid','true');
      else control.removeAttribute('aria-invalid');
    }
    grid.classList.toggle('worksheet-editing', entry?.input === cellInput);
    const entryMode = writing ? 'committing' : point ? 'point' : entry?.mode ?? 'ready';
    grid.dataset.entryMode = entryMode;
    const statusText = renamingTab ? label('编辑状态','Editing') : entry?.formulaIssue ?? {
      ready: label('就绪', 'Ready'), input: label('输入', 'Enter'), edit: label('编辑', 'Edit'),
      point: label('取址', 'Point'), committing: label('提交中', 'Applying'),
    }[entryMode];
    if (!rangeDrag?.moved && !fillDrag?.target && entryStatus.textContent !== statusText) entryStatus.textContent = statusText;
    showGroup();
    positionCellInput();
    refreshFormulaAssistance();
    showZoom();
    reviewBubbles.render();
    const table = activeStructuredTable();
    if (activeHeaderTable!==table?.table.id) { activeHeaderTable=table?.table.id; schedule() }
    // A modal sort preview highlights the proposed record block. Keep
    // the actual anchor, focus and selection unchanged until it closes.
    const highlighted=sortPreview?[sortPreview]:rectangles;
    const tableBounds = tableResize?.target ?? table?.bounds;
    highlightHeadings(rectangles,exactMerge);
    for (const pane of panes) for (const node of pane.surface.querySelectorAll<HTMLTableCellElement>('td[data-cell]')) {
      const row = Number(node.dataset.row);
      const column = Number(node.dataset.column);
      paintTableBoundary(node,row,column,tableBounds);
      const merge = anchoredMerges.get(node.dataset.cell ?? '');
      const bounds = highlighted.find(({ start, end }) => merge ? intersectsSheetMerge(merge, start.row, start.column, end.row, end.column)
        : row >= start.row && row <= end.row && column >= start.column && column <= end.column);
      node.toggleAttribute('data-spill-blocker', Boolean(spillBlock?.cells.has(node.dataset.cell ?? '')));
      if (spillRange && row >= spillRange.start.row && row <= spillRange.end.row
          && column >= spillRange.start.column && column <= spillRange.end.column) {
        const spillOutline = node.querySelector<HTMLElement>('.worksheet-spill-outline');
        const outline = spillOutline ?? element('span', 'worksheet-spill-outline');
        outline.style.borderWidth = rangeEdgeWidths(node, row, column, spillRange);
        if (!spillOutline) {
          outline.setAttribute('aria-hidden', 'true');
          node.append(outline);
        }
      } else if (priorSpill) node.querySelector('.worksheet-spill-outline')?.remove();
      node.toggleAttribute('data-active-row', row === active.row);
      node.toggleAttribute('data-active-column', column === active.column);
      if (bounds) {
        node.setAttribute('aria-selected', 'true');
        const occupied = (r: number,c: number) => highlighted.some(area => selectionContains(area,r,c));
        const edges = [row <= bounds.start.row && !occupied(row-1,column) && 'top',
          (merge?.endRow ?? row) >= bounds.end.row && !occupied((merge?.endRow ?? row)+1,column) && 'bottom',
          column <= bounds.start.column && !occupied(row,column-1) && 'first',
          (merge?.endColumn ?? column) >= bounds.end.column && !occupied(row,(merge?.endColumn ?? column)+1) && 'last'].filter(Boolean);
        if (edges.length) node.dataset.rangeEdges = edges.join(' ');
        else delete node.dataset.rangeEdges;
      } else {
        node.removeAttribute('aria-selected');
        delete node.dataset.rangeEdges;
      }
      node.classList.toggle('worksheet-active-cell', node.dataset.cell === id && pane === activePane);
      paintTouchHandle(node,{row,column},rectangles.length===1 ? rectangles[0] : undefined);
      node.toggleAttribute('data-formula-point', Boolean(point && point.sheetId === current?.sheet.id
        && row >= Math.min(point.anchor.row, point.end.row) && row <= Math.max(point.anchor.row, point.end.row)
        && column >= Math.min(point.anchor.column, point.end.column) && column <= Math.max(point.anchor.column, point.end.column)));
    }
    if (!current) return;
    if (document.activeElement === activePane?.scroller || !entry && document.activeElement === cellInput) {
      const spokenAddress = useR1C1 ? r1c1Address(active) : id;
      const report = [current.sheet.name,spokenAddress,spokenCellValue(cell),...describeCell(active,cell)].join(' · ');
      if (spokenSelection.textContent !== report) spokenSelection.textContent = report;
    }
    if (peers.length) paintPeers();
    paintEmptyPivots();
    updateValidation(id);
    positionFillHandle(to);
    positionTableResize(table?.bounds);
    if (tableResize?.moved) showTableResize();
    const summaryStyles = summaryKey===current.sheet.id+'!'+selectedRanges.join(',') && summaryValues?.mixedStyles;
    let mixedStyles: string[] = [];
    if (isList(summaryStyles)) mixedStyles = summaryStyles.filter(field=>typeof field==='string');
    else if (rectangles.length>1 || address(from)!==address(to)) {
      const initial = sheetFontFlags(cell?.style);
      const fontMixed = new Set<string>();
      for (const value of cells.values()) {
        if (!rectangles.some(area=>selectionContains(area,value.row,value.column))) continue;
        const flags = sheetFontFlags(value.style);
        if (flags.bold!==initial.bold) fontMixed.add('bold');
        if (flags.italic!==initial.italic) fontMixed.add('italic');
        if (flags.underline!==initial.underline) fontMixed.add('underline');
        if (flags.strike!==initial.strike) fontMixed.add('strike');
        if (fontMixed.size===4) break;
      }
      mixedStyles = [...fontMixed];
    }
    const sheetModel=current.sheet;
    const mayWrite = writable() && (!sheetModel.protection?.sheet || rectangles.every(({start,end})=>{
      const allowed=sheetModel.protectedRanges??[];
      if (allowed.some(rule=>!rule.verifier&&!rule.securityDescriptors?.length&&rule.ranges.some(ref=>{
        const area=sheetRange(ref);
        return area && selectionContains(area,start.row,start.column)&&selectionContains(area,end.row,end.column);
      }))) return true;
      if((end.row-start.row+1)*(end.column-start.column+1)>10000)return false;
      for(let row=start.row;row<=end.row;row++)for(let column=start.column;column<=end.column;column++){
        if(!sheetCellWritable(true,allowed,row,column,cells.get(address({row,column}))?.style?.locked!==false))return false;
      }
      return true;
    }));
    const selection: SheetSelection = omitUndefined({ writable:mayWrite, sheet: current.sheet.id, cell: id, range, row: active.row, column: active.column,
      endRow: to.row, endColumn: to.column, hyperlink:cell?.hyperlink,cellControl:cell?.cellControl,value: cell?.formulaBarValue ?? scalar(cell?.value), style: cell?.style,
      ranges: selectedRanges,visibleRange:activeVisibleRange(),mixedStyles:mixedStyles.sort() });
    latestSelection = selection;
    paintFilterStatus();
    summarize(selection.sheet, selectedRanges);
    if (closeQuickFormat && (latestFormatKey !== selection.sheet + '!' + selection.range || entry)) closeQuickFormat();
    const key = JSON.stringify(selection);
    if (key !== lastSelection) { lastSelection = key; options.selected(selection) }
  }
  function positionFillHandle(end: Address): void {
    fillHandle.hidden = fillOptions.hidden = pasteOptions.hidden = painterOptions.hidden = true;
    if (print || entry || !activePane || selectedRanges.length !== 1) return;
    if (paintSource || cameraPlacement) return;
    if (painterChoice && (painterChoice.sheet!==current?.sheet.id || painterChoice.range!==selectedRanges[0])) painterChoice=undefined;
    const canPaste = pasteChoice?.revision===options.revision && pasteChoice.sheet===current?.sheet.id && pasteChoice.range===selectedRanges[0];
    const axis = sheetRangeAxis(selectionBox(origin,extent));
    const canFill = Boolean(!axis && options.fill && writable() && !currentSpill());
    if (!canFill && !canPaste && !painterChoice) return;
    const td = activePane.surface.querySelector<HTMLElement>('td[data-cell="' + address(axis ? active : end) + '"]');
    if (!td) return;
    const cell = td.getBoundingClientRect();
    const viewport = activePane.scroller.getBoundingClientRect();
    const corner = rtl() ? cell.left : cell.right;
    const paneScale = viewport.width / Math.max(1, activePane.scroller.offsetWidth);
    const heading = activePane.headingWidth * paneScale;
    if (corner > viewport.right - (rtl() ? heading : 0) || corner < viewport.left + (rtl() ? 0 : heading)
      || cell.bottom > viewport.bottom || cell.bottom < viewport.top + activePane.headingHeight * paneScale) return;
    const root = grid.getBoundingClientRect();
    const scale = root.width / Math.max(1,grid.clientWidth);
    const hitSize = 14 / scale;
    fillHandle.style.setProperty('--sheet-fill-hit', hitSize + 'px');
    fillHandle.style.setProperty('--sheet-fill-mark', fillMarkSize / scale + 'px');
    fillHandle.style.left = (corner-root.left)/scale-hitSize/2+'px';
    fillHandle.style.top = (cell.bottom-root.top)/scale-hitSize/2+'px';
    fillHandle.hidden = !canFill;
    const option = painterChoice ? painterOptions : canPaste ? pasteOptions : canFill && fillChoice?.sheet===current?.sheet.id && fillChoice?.range===selectedRanges[0] ? fillOptions : undefined;
    if (option) {
      const optionWidth=39;
      option.style.left = Math.min(grid.clientWidth-optionWidth-2,Math.max(1,(corner-root.left)/scale+(rtl()?-optionWidth-6:6)))+'px';
      option.style.top = Math.min(grid.clientHeight-26,Math.max(1,(cell.bottom-root.top)/scale+6))+'px';
      option.hidden = false;
    }
  }
  function activeStructuredTable(): {table:SheetTable; bounds:SelectionRange} | undefined {
    if (print || entry || group.size || supplemental.length || paintSource) return;
    for (const table of current?.sheet.tables ?? []) {
      const bounds = sheetRange(table.range);
      if (bounds && selectionContains(bounds,active.row,active.column)) return {table,bounds};
    }
    return undefined;
  }
  function paintTableBoundary(node: HTMLTableCellElement,row:number,column:number,bounds:SelectionRange | undefined): void {
    const visible = bounds && selectionContains(bounds,row,column)
      && (row===bounds.start.row || row===bounds.end.row || column===bounds.start.column || column===bounds.end.column);
    if (!visible) {
      if (node.hasAttribute('data-table-boundary')) {
        node.querySelector('.worksheet-table-boundary')?.remove();
        node.removeAttribute('data-table-boundary');
      }
      return;
    }
    const outline = node.querySelector<HTMLElement>('.worksheet-table-boundary');
    const layer = outline ?? element('span','worksheet-table-boundary');
    layer.style.borderWidth = rangeEdgeWidths(node,row,column,bounds);
    layer.toggleAttribute('data-preview',Boolean(tableResize?.target));
    layer.toggleAttribute('data-blocked',Boolean(tableResize?.issue));
    if (!outline) {
      layer.setAttribute('aria-hidden','true');
      node.setAttribute('data-table-boundary','');
      node.append(layer);
    }
  }
  function positionTableResize(bounds: SelectionRange | undefined): void {
    tableHandle.hidden = true;
    if (!bounds || !activePane || !options.resizeTable || current?.sheet.protection?.sheet || tableResize?.moved || writing) return;
    const endpoint = {row:axes.rows.at(Math.max(0,axes.rows.offset(bounds.end.row+1)-.01)),
      column:axes.columns.at(Math.max(0,axes.columns.offset(bounds.end.column+1)-.01))};
    const node = activePane.surface.querySelector('td[data-cell="'+address(endpoint)+'"]');
    if (!node) return;
    const cell = node.getBoundingClientRect();
    const viewport = activePane.scroller.getBoundingClientRect();
    const root = grid.getBoundingClientRect();
    const viewScale = viewport.width/Math.max(1,activePane.scroller.offsetWidth);
    const scale = root.width/Math.max(1,grid.clientWidth);
    const corner = rtl() ? cell.left : cell.right;
    // Keep the resize target at the corner unless the selection's fill handle owns that spot.
    const fill = fillHandle.hidden ? undefined : fillHandle.getBoundingClientRect();
    const shared = fill && Math.abs(fill.x+fill.width/2-corner)<14 && Math.abs(fill.y+fill.height/2-cell.bottom)<14;
    const x = corner+(rtl()?1:-1)*(shared?15:7), y=cell.bottom-(shared?12:7), margin=activePane.headingWidth*viewScale;
    if (x-7<viewport.left+(rtl()?0:margin) || x+7>viewport.right-(rtl()?margin:0)
      || y-7<viewport.top+activePane.headingHeight*viewScale || y+7>viewport.bottom) return;
    tableHandle.style.setProperty('--sheet-table-resize-hit',14/scale+'px');
    tableHandle.style.left = (x-root.left-7)/scale+'px';
    tableHandle.style.top = (y-root.top-7)/scale+'px';
    tableHandle.hidden = false;
  }
  function showTableResize(): void {
    if (!tableResize?.target) return;
    const {start,end} = tableResize.target;
    entryStatus.textContent = tableResize.table.displayName+' · '+formatRange(start,end)
      +(tableResize.issue ? ' · '+tableResize.issue : '');
  }
  tableHandle.addEventListener('pointerdown',event=>{
    const table = activeStructuredTable();
    if (event.button!==0 || !activePane || !table || !options.resizeTable || current?.sheet.protection?.sheet
      || writing || tableResize || cellDrag || fillDrag || rangeDrag) return;
    event.preventDefault();
    event.stopPropagation();
    tableResize = { ...createRangePointer(event,activePane),...table };
    focusGrid();
  });
  function previewTableResize(end: Address | undefined): void {
    if (!tableResize || !current) return;
    delete tableResize.target;
    delete tableResize.issue;
    if (end) {
      const {table,bounds:{start}} = tableResize;
      const minRow = start.row+(table.headerRowCount ?? 0)+(table.totalsRowCount ?? 0);
      if (end.column<start.column || end.row<minRow) {
        tableResize.issue = label('表格须保留标题、数据及汇总行','Keep the table header, data and totals rows');
      } else {
        tableResize.target = {sheet:undefined,start,end};
        const merge = (current.sheet.merges ?? []).some(item=>intersectsSheetMerge(item,start.row,start.column,end.row,end.column));
        const overlap = (current.sheet.tables ?? []).some(other=>{
          if (other.id===table.id) return false;
          const bounds = sheetRange(other.range);
          return bounds && bounds.start.row<=end.row && bounds.end.row>=start.row
            && bounds.start.column<=end.column && bounds.end.column>=start.column;
        });
        if (merge) tableResize.issue = label('目标包含合并单元格','The destination contains merged cells');
        else if (overlap) tableResize.issue = label('目标与另一张表格重叠','The destination overlaps another table');
      }
    }
    updateFormula();
    if (!tableResize.target && tableResize.issue) entryStatus.textContent = tableResize.issue;
  }
  function clearTableResize(): void {
    const drag = tableResize;
    if (!drag) return;
    tableResize = undefined;
    stopRangePointer(drag);
    updateFormula();
  }
  function finishTableResize(event: PointerEvent, accept: boolean): void {
    const drag = tableResize;
    if (!drag || drag.pointer!==event.pointerId) return;
    if (accept) releaseRangePointer(event,drag,previewTableResize);
    clearTableResize();
    if (!accept || !drag.moved || !current || !options.resizeTable) return;
    if (drag.issue) { app.alert(drag.issue); return }
    if (!drag.target) return;
    const range = formatRange(drag.target.start,drag.target.end);
    const sheetId = current.sheet.id;
    if (range!==drag.table.range) app.act(()=>options.resizeTable?.(sheetId,drag.table.id,range));
  }
  window.addEventListener('pointermove',event=>{
    if (tableResize) moveRangePointer(event,tableResize,previewTableResize);
  },{signal:options.signal});
  window.addEventListener('pointerup',event=>finishTableResize(event,true),{signal:options.signal});
  window.addEventListener('pointercancel',event=>finishTableResize(event,false),{signal:options.signal});
  grid.addEventListener('lostpointercapture',event=>finishTableResize(event,false),{signal:options.signal});
  window.addEventListener('blur',clearTableResize,{signal:options.signal});
  function paintFillArea(target?: { from: Address; to: Address }, overwrite?: (row: number, column: number, ref: string) => boolean,
    shrink = false, insert?: SheetRangeTransfer['insert']): void {
    const frame=target&&fillDrag?.target?fillBounds(fillDrag,fillDrag.target):undefined;
    for (const node of grid.querySelectorAll<HTMLElement>('td[data-cell]')) {
      const row = Number(node.dataset.row), column = Number(node.dataset.column);
      const inside = Boolean(target && row>=target.from.row && row<=target.to.row && column>=target.from.column && column<=target.to.column);
      node.toggleAttribute('data-fill-preview',inside);
      node.toggleAttribute('data-range-overwrite', Boolean(inside && node.dataset.cell && overwrite?.(row,column,node.dataset.cell)));
      node.toggleAttribute('data-fill-shrink', inside && shrink);
      const prior=node.querySelector(':scope > .worksheet-fill-frame');
      if(frame&&row>=frame.from.row&&row<=frame.to.row&&column>=frame.from.column&&column<=frame.to.column){
        const outline=prior instanceof HTMLElement?prior:element('span','worksheet-fill-frame');
        outline.style.borderBlockStartWidth=row===frame.from.row?'2px':'0';
        outline.style.borderBlockEndWidth=row===frame.to.row?'2px':'0';
        outline.style.borderInlineStartWidth=column===frame.from.column?'2px':'0';
        outline.style.borderInlineEndWidth=column===frame.to.column?'2px':'0';
        if(!prior){outline.setAttribute('aria-hidden','true');node.append(outline)}
      }else prior?.remove();
      if (target && inside && insert && (insert==='right' ? column===target.from.column : row===target.from.row)) {
        node.dataset.insertEdge = insert;
      } else delete node.dataset.insertEdge;
    }
  }
  function fillBounds({from,to,shrink}: NonNullable<typeof fillDrag>, target: Address) {
    return shrink ? { from, to:target }
      : {from:{row:Math.min(from.row,target.row),column:Math.min(from.column,target.column)},
        to:{row:Math.max(to.row,target.row),column:Math.max(to.column,target.column)}};
  }
  fillHandle.addEventListener('pointerdown',event=>{
    if (event.button!==0 || !options.fill || !activePane || fillDrag || cellDrag || rangeDrag || writing || composing) return;
    const source = sheetRange(selectedRanges[0] ?? '');
    if (!source) return;
    event.preventDefault();
    event.stopPropagation();
    fillDrag={...createRangePointer(event,activePane),from:source.start,to:source.end,shrink:false,repeat:event.ctrlKey || event.metaKey};
  });
  function showFillDirection(drag: NonNullable<typeof fillDrag>, target: Address, bounds: {from: Address; to: Address}): void {
    const direction = target.row<drag.from.row ? label('向上','Up') : target.row>drag.to.row ? label('向下','Down')
      : target.column<drag.from.column ? rtl() ? label('向右','Right') : label('向左','Left')
        : rtl() ? label('向左','Left') : label('向右','Right');
    const count = ({from,to}: {from: Address; to: Address}) => (to.row-from.row+1)*(to.column-from.column+1);
    const added = count(bounds)-count(drag);
    const operation = drag.repeat ? label('复制','Copy') : label('填充','Fill');
    entryStatus.textContent = [direction,operation,formatRange(bounds.from,bounds.to),
      label(added+' 格',added+(added===1?' cell':' cells'))].join(' ');
  }
  function updateFillTarget(hit: Address | undefined): void {
    if (!fillDrag) return;
    if (!hit) { delete fillDrag.target; paintFillArea(); updateFormula(); return }
    const {from,to} = fillDrag;
    const overshootRows = Math.max(0,from.row-hit.row,hit.row-to.row);
    const overshootColumns = Math.max(0,from.column-hit.column,hit.column-to.column);
    const inward = !overshootRows && !overshootColumns;
    const vertical = inward ? to.row-hit.row >= to.column-hit.column : overshootRows >= overshootColumns;
    const target = vertical ? { row:hit.row,column:to.column } : { row:to.row,column:hit.column };
    if (address(target) === address(to)) delete fillDrag.target; else fillDrag.target = target;
    fillDrag.shrink = inward;
    if (!fillDrag.target) { paintFillArea(); updateFormula(); return }
    if (inward) {
      const start = vertical ? {row:target.row+1,column:from.column} : {row:from.row,column:target.column+1};
      paintFillArea({from:start,to},undefined,true);
      entryStatus.textContent = label('清空 ', 'Clear ') + formatRange(start,to);
    } else {
      const bounds = fillBounds(fillDrag,target);
      paintFillArea(bounds);
      showFillDirection(fillDrag,target,bounds);
    }
  }
  window.addEventListener('pointermove',event=>{
    if (!fillDrag) return;
    fillDrag.repeat = event.ctrlKey || event.metaKey;
    moveRangePointer(event,fillDrag,updateFillTarget);
  },{signal:options.signal});
  function clearFillDrag(): void {
    const drag = fillDrag;
    if (!drag) return;
    fillDrag = undefined;
    stopRangePointer(drag);
    paintFillArea();
    updateFormula();
  }
  const finishFill = (event: PointerEvent, accept: boolean) => {
    const drag = fillDrag;
    if (!drag || event.pointerId!==drag.pointer) return;
    if (accept) releaseRangePointer(event,drag,updateFillTarget);
    clearFillDrag();
    if (!accept || !options.fill || !current) return;
    const source = formatRange(drag.from,drag.to);
    const sheet = current.sheet.id;
    const mode = drag.shrink ? 'shrink' : event.ctrlKey || event.metaKey ? 'repeat' : 'series';
    if (drag.moved) {
      fillClick = undefined;
      if (!drag.target) return;
      const bounds = fillBounds(drag,drag.target);
      app.act(() => options.fill?.({sheet,range:formatRange(bounds.from,bounds.to),source,mode}));
    } else if (fillClick?.sheet === sheet && fillClick.source === source && event.timeStamp-fillClick.time < 500) {
      fillClick = undefined;
      app.act(() => options.fill?.({sheet,range:source,source,mode,doubleClick:true}));
    } else fillClick = {sheet,source,time:event.timeStamp};
  };
  window.addEventListener('pointerup',event=>finishFill(event,true),{signal:options.signal});
  window.addEventListener('pointercancel',event=>finishFill(event,false),{signal:options.signal});
  grid.addEventListener('lostpointercapture',event=>finishFill(event,false),{signal:options.signal});
  function activeVisibleRange(): string | undefined {
    if (visibleSelection?.sheet===current?.sheet.id && visibleSelection?.result===selectedRanges.join(',')) return visibleSelection.source;
    return undefined;
  }
  function visibleCopyRange(): string | undefined {
    return activeVisibleRange() ?? (selectedRanges.length===1 ? selectedRanges[0] : undefined);
  }
  function copySelection(includeHidden: boolean): void {
    if (!current || print) return;
    const range = includeHidden ? selectedRanges.length===1 ? selectedRanges[0] : undefined : visibleCopyRange();
    if (!range) return;
    const fields = { view:'selection-copy',sheet:current.sheet.id,ranges:[range],includeHidden };
    app.act(async () => {
      const result = await options.read(fields, options.signal);
      if (typeof result.text === 'string' && !options.signal.aborted) {
        await navigator.clipboard.writeText(result.text);
        options.clearClipboardSource?.(true);
      }
    });
  }
  function summarize(sheet?: string, ranges?: string[]): void {
    const key = sheet && ranges ? sheet + '!' + ranges.join(',') : '';
    if (key === summaryKey) return;
    summaryKey = key;
    summaryValues = undefined;
    statistics.render();
    clearTimeout(summaryTimer);
    summaryRequest?.abort();
    if (!sheet || !ranges) return;
    summaryTimer = setTimeout(() => {
      const controller = new AbortController();
      summaryRequest = controller;
      const collect=async ():Promise<Fields>=>{
        let count=0, numericCount=0, unavailable=0, cachedCount=0, cachedSum=0, sum=0, correction=0;
        let first:Fields|undefined, nextRow:number|undefined;
        let minimum=Infinity,maximum=-Infinity;
        do {
          controller.signal.throwIfAborted();
          options.signal.throwIfAborted();
          const page:Fields=await options.read({view:'selection-summary',sheet,ranges,formats:options.editable,
            windowed:true,extrema:true,visibleOnly:statistics.visible,nextRow,expected:first?.expected},controller.signal);
          first??=page;
          count+=numeric(page.count);
          numericCount+=numeric(page.numeric);
          if(typeof page.minimum==='number')minimum=Math.min(minimum,page.minimum);
          if(typeof page.maximum==='number')maximum=Math.max(maximum,page.maximum);
          unavailable+=numeric(page.unavailable);
          cachedCount+=numeric(page.cachedCount);
          cachedSum+=numeric(page.cachedSum);
          const components=isList(page.sumComponents) ? page.sumComponents : [page.sum];
          for (const value of components) {
            if (typeof value!=='number') throw new RangeError('Invalid XLSX summary');
            const total=sum+value;
            correction+=Math.abs(sum)>=Math.abs(value)?(sum-total)+value:(value-total)+sum;
            sum=total;
          }
          if(typeof page.nextRow!=='number') break;
          if(nextRow!==undefined && page.nextRow<=nextRow) throw new Error('Invalid selection cursor');
          nextRow=page.nextRow;
        } while(true);
        const total=sum+correction;
        return {...first,count,numeric:numericCount,...(minimum<=maximum&&{minimum,maximum}),unavailable,cachedCount,cachedSum,sum:Number.isFinite(total)?total:undefined,
          average:numericCount && Number.isFinite(total)?total/numericCount:undefined};
      };
      void collect().then(result => {
        if (controller.signal.aborted || options.signal.aborted || key !== summaryKey) return;
        summaryValues = result;
        const area=ranges.length===1&&sheetRange(itemAt(ranges, 0));
        statistics.render(result,!!area&&area.start.row===area.end.row&&area.start.column===area.end.column);
        if (isList(result.mixedStyles) && !entry && !cellDrag && !rangeDrag && !fillDrag && !tableResize) updateFormula();
      }).catch((error: unknown) => { if (!controller.signal.aborted) console.warn('Spreadsheet selection summary failed', error) });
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
  const circledSheets=options.circledValidationSheets??new Set<string>();
  let circleGeneration=0;
  function paintValidationCircles(){
    const generation=++circleGeneration;
    const sheet=current?.sheet.id;
    grid.querySelectorAll('.sheet-validation-circle').forEach(el=>el.remove());
    if(!sheet||!circledSheets.has(sheet)||!current?.sheet.dataValidations?.length)return;
    const cells=new Map<string,HTMLElement[]>();
    for(const td of grid.querySelectorAll<HTMLElement>('td[data-cell]')){
      const cell=td.dataset.cell;
      if(!cell || !rulesAt(cell).length)continue;
      const nodes=cells.get(cell)??[];
      nodes.push(td);cells.set(cell,nodes);
    }
    const addresses=Array.from(cells.keys());
    if(!addresses.length)return;
    app.act(async()=>{
      for(let i=0;i<addresses.length;i+=4096){
        try{
          const result=await options.read({view:'validationOptions',sheet,checkCells:addresses.slice(i,i+4096)},options.signal);
          if(options.signal.aborted||generation!==circleGeneration||sheet!==current?.sheet.id)return;
          for(const address of isList(result.invalid)?result.invalid:[]){
            if(typeof address!=='string')continue;
            for(const node of cells.get(address)??[]){
              const mark=element('span','sheet-validation-circle');
              mark.setAttribute('role','img');
              mark.setAttribute('aria-label',app.language.startsWith('zh')?'无效数据':'Invalid value');
              node.append(mark);
            }
          }
        }catch(error){
          if(options.signal.aborted||generation!==circleGeneration)return;
          throw error;
        }
      }
    });
  }
  let notice:{sheet:string;cell:string;node:HTMLElement;dismiss:()=>void}|undefined;
  function positionNotice(){
    if(!notice)return;
    const {sheet,cell,node}=notice;
    const target=activePane?.surface.querySelector<HTMLElement>('td[data-cell="'+CSS.escape(cell)+'"]');
    node.hidden=true;
    if(current?.sheet.id!==sheet||!activePane||!target||print)return;
    const rect=target.getBoundingClientRect(),viewport=activePane.scroller.getBoundingClientRect();
    if(!rect.width||rect.left>=viewport.right||rect.right<=viewport.left||rect.top>=viewport.bottom||rect.bottom<=viewport.top)return;
    const bounds=grid.getBoundingClientRect(),scale=bounds.width/grid.offsetWidth||1;
    node.hidden=false;
    positionValidationPrompt(node,grid,undefined,{left:(rect.left-bounds.left)/scale,
      top:(rect.top-bounds.top)/scale,bottom:(rect.bottom-bounds.top)/scale});
  }
  function updateValidation(id: string): void {
    positionNotice();
    validationList.hidden = validationPrompt.hidden = true;
    if (!writable() || print || entry || !current) return;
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
      const rightToLeft = rtl();
      const paneScale = viewport.width / Math.max(1,activePane.scroller.offsetWidth);
      const start = viewport.left + (rightToLeft ? 0 : activePane.headingWidth * paneScale);
      const end = viewport.left + activePane.scroller.clientWidth * paneScale - (rightToLeft ? activePane.headingWidth * paneScale : 0);
      const topEdge = viewport.top + activePane.headingHeight * paneScale;
      const visibleTop = Math.max(topEdge,rect.top);
      const visibleBottom = Math.min(viewport.top + activePane.scroller.clientHeight * paneScale,rect.bottom);
      const width = 18 * scale, gap = 8;
      const trailing = rightToLeft ? rect.left-gap-width : rect.right+gap;
      const leading = rightToLeft ? rect.right+gap : rect.left-gap-width;
      const inside = rightToLeft ? rect.right-width : rect.left;
      const fits = (x: number) => x>=start && x+width<=end;
      if (end-start>=width && visibleBottom-visibleTop>=8) {
        const x = fits(trailing) ? trailing : fits(leading) ? leading : Math.max(start,Math.min(end-width,inside));
        validationList.style.left = (x-gridRect.left)/scale + 'px';
        validationList.style.top = (visibleTop-gridRect.top)/scale + 'px';
        validationList.style.height = Math.min(22,(visibleBottom-visibleTop)/scale) + 'px';
        validationList.hidden = false;
      }
    }
    const prompt = rules.find(rule => rule.showInputMessage && (rule.promptTitle || rule.prompt)
      && !current?.sheet.dataValidationCollections?.[rule.source]?.disablePrompts);
    if (!prompt || dismissedPrompt === key) return;
    validationPrompt.replaceChildren(...(prompt.promptTitle ? [element('strong', '', prompt.promptTitle)] : []),
      ...(prompt.prompt ? [element('p', '', prompt.prompt)] : []));
    validationPrompt.dataset.cell = id;
    validationPrompt.hidden = false;
    positionValidationPrompt(validationPrompt,grid,current.sheet.dataValidationCollections?.[prompt.source],{left,top,bottom});
  }
  function openValidationChoices(): void {
    const target = currentEntry();
    if (!target || validationList.hidden || writing) return;
    const size = 35;
    const page = (offset: number) => app.act(async () => {
      const result = await options.read({ view: 'validationOptions', sheet: target.sheetId, cell: target.cell, offset, count: size, includeBlanks:true }, options.signal);
      const latest = currentEntry();
      if (latest?.sheetId !== target.sheetId || latest.cell !== target.cell || validationList.hidden) return;
      const values = isList(result.options) ? result.options.filter(value => value === null || typeof value === 'string' || typeof value === 'boolean' || typeof value === 'number') : [];
      const items = values.map(value => ({ label: scalar(value), ...(scalar(value)===target.original && {icon:'check'}), run: () => {
        const now=currentEntry();
        if (writing || now?.sheetId!==target.sheetId || now.cell!==target.cell || !now.writable || validationList.hidden) return;
        focusGrid();
        writing = true;
        app.act(() => options.commitValue(target.sheetId, target.cell, value).finally(() => { writing = false }));
      } }));
      if (offset) items.unshift({ label: app.tr('previousPage'), icon: 'chevron-left', run: () => page(offset - size) });
      if (offset + size < numeric(result.total)) items.push({ label: app.tr('nextPage'), icon: 'chevron-right', run: () => page(offset + size) });
      app.popups.menu(validationList, items.length ? items : [{ label: app.tr('noMatch'), disabled: true, run: () => {} }],{
        restoreFocus: cellInput,
        onClose: () => validationList.setAttribute('aria-expanded','false'),
      });
      validationList.setAttribute('aria-expanded','true');
      const selected=items.find(item=>item.icon==='check');
      if (selected) {
        const active=[...document.querySelectorAll<HTMLElement>('#overlays [role=menuitem]')].find(node=>node.getAttribute('aria-label')===selected.label);
        active?.focus({preventScroll:true});
        active?.scrollIntoView({block:'nearest'});
      }
    });
    page(0);
  }
  const formatRange = (start: Address, end: Address) => address(start) === address(end) ? address(start) : address(start) + ':' + address(end);
  function selectionAreas() {
    return combineSheetSelections([...supplemental,selectionBox(origin,extent)])
      .sort((a,b)=>a.start.row-b.start.row || a.start.column-b.start.column);
  }
  function restoreVisibleRange(range?: string): void {
    visibleSelection = undefined;
    const bounds = range && sheetRange(range);
    if (!range || !bounds || !current) return;
    const rows = axes.rows.visibleSpans(bounds.start.row,bounds.end.row);
    const columns = axes.columns.visibleSpans(bounds.start.column,bounds.end.column);
    if (rows.length*columns.length>64) return;
    const result = rows.flatMap(row=>columns.map(column=>formatRange(
      {row:row.first,column:column.first},{row:row.last,column:column.last}))).join(',');
    if (result===selectionAreas().map(area=>formatRange(area.start,area.end)).join(',')) {
      visibleSelection = {sheet:current.sheet.id,source:range,result};
    }
  }
  function paneLayout(): string {
    const pane = effectiveView()?.pane;
    return pane ? JSON.stringify([pane.state,pane.xSplit,pane.ySplit,pane.topLeftCell]) : '';
  }
  function frozenSelectionKey():string|undefined {
    const view=effectiveView();
    return view?.pane?.state?.startsWith('frozen')
      ? JSON.stringify([view.pane.activePane,view.pane.topLeftCell,view.selections]) : undefined;
  }
  // Frozen bands are painted within one DOM pane. Persist the address of
  // the independently scrolling content, not the fixed top-left cell.
  let lastFrozenPosition:string|undefined;
  function frozenPosition(){
    if(!current||!options.editable||customViewGuid||!activePane||!options.zoomEdits||
      print||entry||!current.sheet.view?.pane?.state?.startsWith('frozen'))return;
    const frozen=frozenPanes();
    const column=axes.columns.at(axes.columns.offset(frozen.column+1)+scrollX(activePane)+.5);
    const row=axes.rows.at(axes.rows.offset(frozen.row+1)+scrollY(activePane)+.5);
    const areas=selectionAreas();
    return {second:address({column,row}),active:address(active),ranges:areas.map(area=>formatRange(area.start,area.end)),
      activeCellId:areas.findIndex(area=>selectionContains(area,active.row,active.column))};
  }
  function rememberGrid(): void {
    if (!activePane || panes.some(({scroller})=>!scroller.clientWidth || !scroller.clientHeight)) return;
    initializePanePositions();
    if (initialPanePositions) return;
    const offsets = Object.fromEntries(panes.map(pane => [pane.name, { x: pane.lastX, y: pane.lastY }]));
    const snapshot = JSON.stringify({
      active: address(active), origin: address(origin), extent: address(extent),
      focusedWithin: navigatedWithin===active||undefined,
      additional: supplemental.map(range => formatRange(range.start, range.end)),
      visibleRange: activeVisibleRange(),
      layout: paneLayout(), frozenSelection:frozenSelectionKey(), activePane: activePane.name, offsets,
    });
    if (current && options.zoomEdits?.trackingSplit(current.sheet)) recordSplitSelection();
    const position=frozenPosition();
    if(position&&current){
      const key=JSON.stringify(position);
      if(lastFrozenPosition!==key)options.zoomEdits?.recordFrozen(current.sheet,position);
      lastFrozenPosition=key;
    }
    localStorage.setItem(sheetStorage() + ':grid', snapshot);
  }
  function recordSplitSelection() {
    if (!current || !options.editable || customViewGuid || !activePane || !options.zoomEdits ||
        !panes[0] || panes.length<2 || print || entry || current.sheet.view?.pane?.state!=='split') return;
    const first = panes[0];
    const right = panes.find(p=>p.columnBand) ?? first;
    const lower = panes.find(p=>p.rowBand) ?? first;
    const originAt=(col:GridPane,row:GridPane)=>address({
      column:axes.columns.at(scrollX(col)+.5),row:axes.rows.at(scrollY(row)+.5),
    });
    const areas=selectionAreas();
    options.zoomEdits.recordSplit(current.sheet,{
      topLeftCell:originAt(first,first),second:originAt(right,lower),pane:activePane.name,
      visible:panes.map(p=>p.name),active:address(active),ranges:areas.map(area=>formatRange(area.start,area.end)),
      activeCellId:areas.findIndex(area=>selectionContains(area,active.row,active.column)),
    });
  }
  function restoreGrid(view: ReturnType<typeof worksheetPanes>): void {
    const raw = localStorage.getItem(sheetStorage() + ':grid');
    let saved: { frozenSelection?:string; active?: string; origin?: string; extent?: string; focusedWithin?: boolean; additional?: string[]; visibleRange?: string; layout?: string;
      activePane?: SheetPaneName; offsets?: Partial<Record<SheetPaneName, { x: number; y: number }>> } = {};
    if (raw) {
      try {
        const data = readSheetSettings(raw);
        for (const key of ['frozenSelection','active','origin','extent','visibleRange','layout'] as const)
          if (typeof data[key] === 'string') saved[key] = data[key];
        if (typeof data.focusedWithin === 'boolean') saved.focusedWithin = data.focusedWithin;
        if (isStringList(data.additional)) saved.additional = data.additional;
        for (const pane of ['topLeft','topRight','bottomLeft','bottomRight'] as const) {
          if (data.activePane === pane) saved.activePane = pane;
          const offset = isSheetRecord(data.offsets) ? data.offsets[pane] : undefined;
          if (isSheetRecord(offset) && typeof offset.x === 'number' && typeof offset.y === 'number')
            (saved.offsets ??= {})[pane] = { x: offset.x, y: offset.y };
        }
      } catch { /* Start at A1. */ }
    }
    // An undo or a second writer can switch quadrants without changing the
    // freeze line. In that case the native selection supersedes the old cache.
    const selectionKey=frozenSelectionKey();
    if(selectionKey && saved.frozenSelection && saved.frozenSelection!==selectionKey)saved={};
    const restoreOffsets = saved.layout === paneLayout();
    const initialPane = (restoreOffsets ? saved.activePane : undefined) ?? view.activePane.name;
    activePane = panes.find(pane => pane.name === initialPane) ?? panes[0];
    const nativeView=effectiveView();
    const frozenView=nativeView?.pane?.state?.startsWith('frozen');
    const nativePane=frozenView ? nativeView?.pane?.activePane??'topLeft' : activePane?.name;
    const nativeSelection = nativeView?.selections?.find(selection => (selection.pane??'topLeft') === nativePane);
    const restored = anchorOf(sheetAddress(saved.active ?? nativeSelection?.activeCell ?? 'A1') ?? { row: 1, column: 1 });
    active = { ...restored };
    for (const group of current?.sheet.outlineGroups ?? []) {
      const {axis,first,last,summary,collapsed} = group;
      const size = axis==='row' ? axes.rows.size : axes.columns.size;
      if (collapsed && active[axis]>=first && active[axis]<=last && !size(active[axis]) && size(summary)>0) active[axis]=summary;
    }
    revealOutlineSummary = address(active)!==address(restored);
    active = anchorOf(active);
    navigatedWithin=saved.focusedWithin ? active : undefined;
    const ranged = saved.origin !== (saved.extent ?? saved.active);
    origin = ranged ? anchorOf(sheetAddress(saved.origin ?? '') ?? active) : active;
    extent = ranged ? sheetAddress(saved.extent ?? saved.active ?? '') ?? active : active;
    supplemental = (saved.additional ?? []).map(sheetRange).filter(range => range !== undefined);
    if (!saved.active && (frozenView || nativeView?.pane?.state==='split') && nativeSelection?.ranges?.length) {
      const index=nativeSelection.activeCellId??0;
      const range=sheetRange(nativeSelection.ranges[index]??'');
      if (range && selectionContains(range,active.row,active.column)) {
        origin=range.start;
        extent=range.end;
        supplemental=nativeSelection.ranges.flatMap((ref,i)=>i===index?[]:sheetRange(ref)??[]);
        navigatedWithin=active;
      }
    }
    restoreVisibleRange(typeof saved.visibleRange==='string' ? saved.visibleRange : undefined);
    const frozen = frozenPanes();
    const frozenStart = sheetAddress(effectiveView()?.pane?.topLeftCell ?? '');
    const positions = new Map<GridPane, { x: number; y: number }>();
    for (const [index, pane] of panes.entries()) {
      const offset = restoreOffsets ? saved.offsets?.[pane.name] : undefined;
      const start = itemAt(view.panes, index);
      const x = frozenView ? axes.columns.offset(frozenStart?.column ?? frozen.column + 1) - axes.columns.offset(frozen.column + 1)
        : axes.columns.offset(start.column);
      const y = frozenView ? axes.rows.offset(frozenStart?.row ?? frozen.row + 1) - axes.rows.offset(frozen.row + 1)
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
      moveY(pane,y);
      pane.lastX = scrollX(pane);
      pane.lastY = scrollY(pane);
    }
    lastFrozenPosition=JSON.stringify(frozenPosition());
    if (revealOutlineSummary) {
      revealOutlineSummary = false;
      revealActiveCell();
    }
  }
  function choose(target: Address, reveal = false, extend = false, append = false): void {
    if (!selectable(target)) return;
    initializePanePositions();
    const nextActive = extend ? active : anchorOf(target);
    const nextOrigin = extend ? origin : nextActive;
    const nextExtent = extend ? target : nextActive;
    const additional = append ? selectedRanges.map(sheetRange).filter(range => range !== undefined) : extend ? supplemental : [];
    if (additional.length && combineSheetSelections([...additional, selectionBox(nextOrigin,nextExtent)]).length > 64) return;
    fillChoice = undefined;
    clearDrawingSelection();
    supplemental = additional;
    active = nextActive;
    origin = nextOrigin;
    extent = nextExtent;
    if (reveal) revealActiveCell(extend ? target : active);
    updateFormula();
    rememberGrid();
  }
  function revealActiveCell(target = active): void {
    const pane = activePane;
    if (!pane) return;
    const left = axes.columns.offset(target.column);
    const top = axes.rows.offset(target.row);
    const right = left + axes.columns.size(target.column);
    const bottom = top + axes.rows.size(target.row);
    const frozen = frozenPanes();
    const pinnedX = axes.columns.offset(frozen.column + 1);
    const pinnedY = axes.rows.offset(frozen.row + 1);
    const x = scrollX(pane);
    const y = scrollY(pane);
    const revealX = target.column > frozen.column && (left < x + pinnedX || right + pane.headingWidth > x + pane.scroller.clientWidth);
    const revealY = target.row > frozen.row && (top < y + pinnedY || bottom + pane.headingHeight > y + pane.scroller.clientHeight);
    const jump = (frozen.row || frozen.column) && document.activeElement === nameBox;
    const nextX = jump && left >= x + pinnedX
      ? fitOffset(axes.columns,target.column,target.column,frozen.column,pane.scroller.clientWidth - pane.headingWidth)
      : Math.max(0, left - pinnedX);
    const nextY = jump && top >= y + pinnedY
      ? fitOffset(axes.rows,target.row,target.row,frozen.row,pane.scroller.clientHeight - pane.headingHeight)
      : Math.max(0, top - pinnedY);
    movePane(pane, revealX ? nextX : x, revealY ? nextY : y);
    nameBoxJump=document.activeElement===nameBox&&(revealX||revealY)
      ?{pane,origin,x,y,afterX:scrollX(pane),afterY:scrollY(pane)}:undefined;
  }
  function selectionAnchor(): SheetViewAnchor | undefined {
    if (!current || print) return;
    return { sheet: current.sheet.id, active, origin, extent, additional: supplemental.slice(), ...optionalField('pane', activePane?.name),
      ...optionalField('visibleRange', activeVisibleRange()) };
  }
  function selectBounds(start: Address, end: Address, additional:SelectionRange[]=[]): void {
    fillChoice = undefined;
    clearDrawingSelection();
    origin = start;
    extent = end;
    supplemental = additional;
    updateFormula();
    rememberGrid();
  }
  function selectEntireSheet(firstCell=false): void {
    const source = selectionAnchor();
    if (!source || composing || writing) return;
    const start = { row: 1, column: 1 };
    const end = { row: sheetLimits.rows, column: sheetLimits.columns };
    const next=firstCell ? anchorOf({row:axes.rows.at(0),column:axes.columns.at(0)}) : source.active;
    if (entry) { submitEntry(true, { ...source, active:next,origin: start, extent: end, additional: [] }); return }
    if(firstCell){active=next;navigatedWithin=active}
    selectBounds(start, end);
    focusGrid();
  }
  function requestNavigation(fields: Fields, apply: (result: Fields) => void, requireGridFocus = true): void {
    const source = selectionAnchor();
    if (!source) return;
    const request = ++navigation;
    app.act(async () => {
      const result = await options.read({ ...fields, sheet: source.sheet }, options.signal);
      if (request !== navigation || options.signal.aborted || entry || writing || current?.sheet.id !== source.sheet
          || active !== source.active || origin !== source.origin || extent !== source.extent || activePane?.name !== source.pane
          || requireGridFocus && document.activeElement !== cellInput && document.activeElement !== activePane?.scroller) return;
      apply(result);
    });
  }
  function selectCellsByCondition(mode:string,valueTypes:string[]=[],navigate=false): void {
    const source = selectionAnchor();
    if (options.signal.aborted || !source || !current || entry || writing || composing || !selectedRanges.length) return;
    const single = selectedRanges[0];
    const ranges = mode!=='visible' && selectedRanges.length===1 && single===address(active)
      ? [formatRange({row:1,column:1},{row:Math.max(1,current.sheet.maxRow),column:Math.max(1,current.sheet.maxColumn)})] : selectedRanges.slice();
    focusGrid();
    const select=(result:Fields)=>{
      if (options.signal.aborted) return;
      const found = isList(result.ranges) ? result.ranges.flatMap(value=>{
        const range = typeof value==='string' && sheetRange(value);
        return range ? [range] : [];
      }) : [];
      const areas = combineSheetSelections(found);
      if (result.tooMany || areas.length>64) {
        app.alert(label('匹配区域过多，请缩小选区','Too many matching areas. Select a smaller range.'));
        return;
      }
      if (!areas.length) { app.alert(label('所选范围没有匹配的单元格','No cells in the selection match')); return }
      const activeArea = areas.find(area=>selectionContains(area,source.active.row,source.active.column));
      const primary = activeArea ?? itemAt(areas, 0);
      const visibleRange = mode==='visible' && ranges.length===1 ? formatRange({
        row:Math.min(...areas.map(area=>area.start.row)),column:Math.min(...areas.map(area=>area.start.column)),
      },{
        row:Math.max(...areas.map(area=>area.end.row)),column:Math.max(...areas.map(area=>area.end.column)),
      }) : undefined;
      restoreSelection(omitUndefined({...source,active:activeArea ? source.active : primary.start,origin:primary.start,extent:primary.end,
        additional:areas.filter(area=>area!==primary),visibleRange}),navigate&&mode==='visible');
      focusGrid();
      schedule();
    };
    if (mode==='region') {
      selectDataRegion();
    } else if (mode==='last') {
      const sheet=current.sheet;
      locate(sheet.id,sheetColumn(Math.max(1,sheet.maxColumn))+Math.max(1,sheet.maxRow));
    } else if (mode==='objects') {
      const target=activePane?.drawings.find(({node})=>drawingActivators.has(node));
      if (target) { drawingActivators.get(target.node)?.();target.node.focus() }
      else app.alert(label('当前工作表没有可选择的对象','No selectable objects on this sheet'));
    } else if (mode==='comments'||mode==='merges') {
      const candidates=mode==='comments'?[...reviewMarks.keys()]:(current.sheet.merges??[]).map(merge=>
        formatRange({row:merge.startRow,column:merge.startColumn},{row:merge.endRow,column:merge.endColumn}));
      select({ranges:candidates.filter(ref=>{
        const target=sheetRange(ref);
        return target && ranges.some(value=>{
          const area=sheetRange(value);
          return area && selectionContains(area,target.start.row,target.start.column);
        });
      })});
    } else requestNavigation({view:'selection-locate',ranges,mode,valueTypes,basis:address(active)},select,false);
  }
  function selectDataRegion(): void {
    if (selectedRanges.length === 1 && selectedRanges[0] === 'A1:XFD1048576') return;
    const cell = address(active);
    requestNavigation({ view: 'selection-region', cell, ranges: [cell] }, result => {
      const reference = stringValue(result.expanded);
      const bounds = reference && sheetRange(reference);
      if (bounds && (selectedRanges.length !== 1 || selectedRanges[0] !== reference)) selectBounds(bounds.start, bounds.end);
      else selectEntireSheet();
    });
  }
  function restoreSelection(source: SheetViewAnchor, navigating = false): void {
    const target = available.find(item => item.sheet.id === source.sheet);
    if (!target) return;
    if (print) setPrint(false);
    changeSheet(target.index);
    activePane = panes.find(item => item.name === source.pane) ?? activePane;
    initializePanePositions();
    fillChoice = undefined;
    clearDrawingSelection();
    active = anchorOf(source.active);
    navigatedWithin = navigating ? active : undefined;
    origin = source.origin;
    extent = source.extent;
    supplemental = source.additional.slice();
    restoreVisibleRange(source.visibleRange);
    revealActiveCell();
    updateFormula();
    rememberGrid();
  }
  function paintTouchHandle(node:HTMLTableCellElement,position:Address,range:SelectionRange|undefined): void {
    if (node.hasAttribute('data-touch-handle')) {
      node.querySelectorAll(':scope > .worksheet-touch-handle').forEach(handle=>handle.remove());
      node.removeAttribute('data-touch-handle');
    }
    if (!touchSelection || !range || entry || writing || print) return;
    for (const end of ['start','end'] as const) {
      if (address(range[end])!==address(position)) continue;
      const handle=button(end==='start' ? label('选区起点','Selection start') : label('选区终点','Selection end'),
        ()=>{},undefined,'worksheet-touch-handle');
      handle.replaceChildren();
      handle.dataset.touchEndpoint=end;
      handle.addEventListener('pointerdown',event=>touchRangeResize(event,node,end));
      node.append(handle);
      node.setAttribute('data-touch-handle','');
    }
  }
  function touchRangeResize(event:PointerEvent,node:HTMLElement,endpoint:'start'|'end'): void {
    const pane=paneAt(node),initial=selectionAnchor();
    if (!pane || !initial || event.button!==0 || touchSelectionDrag || entry || writing) return;
    event.preventDefault();
    event.stopPropagation();
    const gesture=createRangePointer(event,pane);
    // Capture immediately because moving the selection repaints its endpoint button.
    grid.setPointerCapture(event.pointerId);
    const controller = new AbortController();
    const signal=AbortSignal.any([controller.signal,options.signal]);
    const move=(point:Address|undefined)=>{
      if (!point || current?.sheet.id!==initial.sheet) return;
      const fixed=endpoint==='start' ? initial.extent : initial.origin;
      const range=selectionBox(fixed,point);
      restoreSelection({...initial,active:range.start,origin:range.start,extent:range.end});
    };
    const clear=(cancel:boolean)=>{
      touchSelectionDrag=undefined;
      controller.abort();
      stopRangePointer(gesture);
      if (cancel) restoreSelection(initial);
      focusGrid();
    };
    touchSelectionDrag=()=>clear(true);
    window.addEventListener('pointermove',event=>moveRangePointer(event,gesture,move),{signal});
    window.addEventListener('pointerup',event=>{
      if (event.pointerId!==gesture.pointer) return;
      releaseRangePointer(event,gesture,move);
      clear(false);
    },{signal});
    grid.addEventListener('lostpointercapture',event=>{ if (event.pointerId===gesture.pointer) clear(true) },{signal});
    window.addEventListener('keydown',event=>{
      if (event.key!=='Escape' || isComposing(event)) return;
      event.preventDefault();
      event.stopImmediatePropagation();
      clear(true);
    },{signal,capture:true});
  }
  function selectGridAxis(axis: 'row' | 'column', index: number, extend = false, append = false): void {
    const source = selectionAnchor();
    if (!source || composing || writing) return;
    const anchor = extend ? source.origin[axis] : index;
    const from = axis === 'row' ? { row: anchor, column: 1 } : { row: 1, column: anchor };
    const to = axis === 'row' ? { row: index, column: sheetLimits.columns } : { row: sheetLimits.rows, column: index };
    // An entire axis starts at the first visible cell belonging to that axis.
    // A merged title anchored in another column is not part of this column.
    const other=axis==='row'?'column':'row';
    const sizes=axis==='row'?axes.columns:axes.rows;
    let next=extend?source.active:{...from,[other]:sizes.at(0)};
    if(!extend){
      let merge=mergeAt(next);
      while(merge && (axis==='row'?merge.startRow:merge.startColumn)!==index){
        const last=axis==='row'?merge.endColumn:merge.endRow;
        if(last>=sheetLimits[other==='row'?'rows':'columns'])break;
        const nextIndex=sizes.at(sizes.offset(last+1));
        if(nextIndex<=last)break;
        next={...next,[other]:nextIndex};
        merge=mergeAt(next);
      }
      next=anchorOf(next);
    }
    const additional = append ? selectedRanges.map(sheetRange).filter(range => range !== undefined) : extend ? source.additional : [];
    if (additional.length && combineSheetSelections([...additional, selectionBox(from, to)]).length > 64) return;
    if (entry) {
      submitEntry(true, { ...source, active: next, origin: from, extent: to, additional });
      return;
    }
    fillChoice = undefined;
    clearDrawingSelection();
    active = next;
    navigatedWithin=active;
    origin = from;
    extent = to;
    supplemental = additional;
    updateFormula();
    rememberGrid();
  }
  function nextVisible(axis: Axis, index: number, step: number, maximum: number): number {
    if (step === 0) return index;
    if (step > 0) return index === maximum ? index : axis.at(axis.offset(index + 1));
    return index === 1 ? index : axis.at(Math.max(0, axis.offset(index) - .01));
  }
  function inputDestination(source: SheetViewAnchor, axis: 'row' | 'column', direction: number): SheetViewAnchor {
    const sheet = available.find(item => item.sheet.id === source.sheet)?.sheet;
    const layout = sheet === current?.sheet ? axes : sheetAxes(sheet?.layout);
    const first = axis === 'row' ? layout.rows : layout.columns;
    const second = axis === 'row' ? layout.columns : layout.rows;
    const other = axis === 'row' ? 'column' : 'row';
    const limit = axis === 'row' ? sheetLimits.rows : sheetLimits.columns;
    const otherLimit = axis === 'row' ? sheetLimits.columns : sheetLimits.rows;
    const at = source.active;
    const merge = sheet?.merges?.find(item => intersectsSheetMerge(item, at.row, at.column, at.row, at.column));
    const edge = direction > 0 && merge ? axis === 'row' ? merge.endRow : merge.endColumn : at[axis];
    const coordinate = nextVisible(first, edge, direction, limit);
    const ranges = combineSheetSelections([...source.additional, selectionBox(source.origin, source.extent)]);
    const within = (target: Address, range: SelectionRange) => target.row >= range.start.row && target.row <= range.end.row
      && target.column >= range.start.column && target.column <= range.end.column;
    const area = ranges.findIndex(range => within(at, range));
    const range = ranges[area];
    if (range && (ranges.length > 1 || address(range.start) !== address(range.end))) {
      const next = { ...at, [axis]: coordinate };
      if (coordinate !== at[axis] && within(next, range)) return { ...source, active: next };
      const adjacent = nextVisible(second, at[other], direction, otherLimit);
      const advances = adjacent !== at[other] && adjacent >= range.start[other] && adjacent <= range.end[other];
      const wrap = advances ? range : itemAt(ranges, (area + direction + ranges.length) % ranges.length);
      const boundary = direction > 0 ? wrap.start : wrap.end;
      const visible = (index: number, measure: Axis) => direction > 0
        ? measure.at(measure.offset(index)) : measure.at(Math.max(0, measure.offset(index + 1) - .01));
      const target = { ...boundary, [axis]: visible(boundary[axis], first),
        [other]: advances ? adjacent : visible(boundary[other], second) };
      return within(target, wrap) ? { ...source, active: target } : source;
    }
    if (coordinate === at[axis]) return source;
    const next = { ...at, [axis]: coordinate };
    return { ...source, active: next, origin: next, extent: next, additional: [] };
  }
  function navigateInput(axis: 'row' | 'column', direction: number): void {
    const source = selectionAnchor();
    if (source) restoreSelection(inputDestination(source, axis, direction),true);
    focusGrid();
  }
  function currentEntry(): FormulaEntry | undefined {
    if (!current) return undefined;
    const id = address(active);
    const original = cells.get(id);
    return { sheetId: current.sheet.id, cell: id, original: editableText(original), writable: writable(),
      numeric: numericTarget(original?.textKind, original?.style?.numberFormat),
      textOnly: original?.style?.numberFormat === '@' && !original.formula, ...optionalField('numberFormat', original?.style?.numberFormat) };
  }
  function showSourceAddress(draft: CellDraft): string {
    const name = available.find(item => item.sheet.id === draft.sheetId)?.sheet.name;
    const reference = useR1C1 ? r1c1Address(draft.selection.active) : draft.cell;
    return name ? "'" + name.replaceAll("'", "''") + "'!" + reference : reference;
  }
  function positionCellInput(): void {
    if (!options.editable || !activePane) return;
    const id = entry?.cell ?? address(active);
    cellInput.dataset.cell = id;
    cellInput.setAttribute('aria-label', (current?.sheet.name ?? '') + ' ' + id + ' · ' + app.tr('value'));
    const cell = activePane.surface.querySelector<HTMLTableCellElement>('td[data-cell="' + id + '"]');
    const rect = cell?.getBoundingClientRect();
    const root = grid.getBoundingClientRect();
    const viewport = activePane.scroller.getBoundingClientRect();
    if (!cell || !rect || !root.width || !root.height || entry && entry.sheetId !== current?.sheet.id
      || rect.right <= viewport.left || rect.left >= viewport.right || rect.bottom <= viewport.top || rect.top >= viewport.bottom) {
      delete cellInput.dataset.positioned;
      return;
    }
    const scaleX = root.width / grid.offsetWidth;
    const scaleY = root.height / grid.offsetHeight;
    const paneScale = viewport.width / activePane.scroller.offsetWidth / scaleX;
    const style = getComputedStyle(cell);
    const content = cells.get(id);
    const alignment = content?.conditionalFormatting?.style?.textAlign ?? content?.style?.textAlign;
    const maxHeight = (viewport.bottom - rect.top) / scaleY;
    const cellHeight = Math.min(rect.height / scaleY, maxHeight);
    const fontSize = parseFloat(style.fontSize) * paneScale;
    const lineHeight = fontSize * 1.15;
    cellInput.wrap = content?.style?.wrapText ? 'soft' : 'off';
    Object.assign(cellInput.style, {
      left: (rect.left - root.left) / scaleX + 'px', top: (rect.top - root.top) / scaleY + 'px',
      width: Math.min(rect.width, viewport.right - rect.left) / scaleX + 'px',
      height: cellHeight + 'px',
      fontFamily: style.fontFamily, fontWeight: style.fontWeight, fontStyle: style.fontStyle,
      fontSize: fontSize + 'px', lineHeight: lineHeight + 'px', color: style.color,
      paddingBlockStart: (cellInput.value.includes('\n') || content?.style?.wrapText ? 0 : Math.max(0, (cellHeight - lineHeight) / 2)) + 'px',
      backgroundColor: style.backgroundColor === 'rgba(0, 0, 0, 0)' ? 'var(--sheet-surface)' : style.backgroundColor,
      textAlign: alignment ?? (content?.textKind === 'number' || content?.textKind === 'date' ? 'right' : 'start'),
    });
    if (entry?.input === cellInput) cellInput.style.height = Math.min(maxHeight, Math.max(cellHeight, cellInput.scrollHeight)) + 'px';
    cellInput.dataset.positioned = '';
    if (entry?.input===cellInput) assistance?.position();
  }
  function focusGrid(): void {
    const target = entry && !writing ? entry.input : writable() && !writing ? cellInput : activePane?.scroller;
    target?.focus({ preventScroll: true });
  }
  function cycleFocus(from:Element,step:1|-1,side?:HTMLElement): boolean {
    if (entry || composing || writing || print || !current) return false;
    const stops = [grid,nameBox,formulaBar,tabs,...(side ? [side] : [])];
    const index = stops.findIndex(target=>target.contains(from));
    const target = itemAt(stops, (index<0 ? step===1 ? 0 : stops.length-1 : (index+step+stops.length)%stops.length));
    if (target===grid) {
      focusGrid();
    } else if (target===tabs) {
      tabs.querySelector<HTMLElement>('[aria-selected="true"]')?.focus({preventScroll:true});
    } else {
      quietFormulaFocus = target===formulaBar;
      try { target.focus({preventScroll:true}) } finally { quietFormulaFocus = false }
    }
    return true;
  }
  function syncEntryInput(draft: CellDraft): void {
    const source = draft.input;
    const peer = source === formulaBar ? cellInput : formulaBar;
    if (peer.value !== source.value) peer.value = source.value;
    peer.setSelectionRange(source.selectionStart, source.selectionEnd, source.selectionDirection ?? undefined);
  }
  function trackRichInput(draft: CellDraft): void {
    const prior = draft.richText;
    const value = draft.input.value;
    if (!prior || composing || prior.text === value) return;
    prior.edits.push(textReplacement(prior.text,value));
    prior.text = value;
  }
  function transferEntryInput(control: HTMLTextAreaElement): void {
    if (!entry || entry.input === control || composing || writing) return;
    syncEntryInput(entry);
    entry.input = control;
    control.focus({ preventScroll: true });
    updateFormula();
  }
  function autoSum(fn='SUM'):void {
    const target = currentEntry();
    if (!target?.writable || writing || entry || wizardSheet || print) return;
    app.act(async()=>{
      const response=await options.read({view:'auto-sum-plan',sheet:target.sheetId,range:target.cell},options.signal);
      const formula = records(response.plan)[0]?.formula;
      if (typeof formula!=='string' || !formula || options.signal.aborted || current?.sheet.id!==target.sheetId || address(active)!==target.cell || entry || wizardSheet) return;
      const draft=showFormula('='+formula.replace(/^SUM\(/u,fn+'('),active);
      startEntry(formulaBar,draft,undefined,commonFunctions()[0]);
      formulaBar.setSelectionRange(Math.max(draft.indexOf('('),draft.indexOf(','))+1,draft.lastIndexOf(')'));
      if (entry) syncEntryInput(entry);
      refreshFormulaAssistance();
    });
  }
  function insertFunction(category?:string,initialName?:string,draft?:CellDraft):void {
    const target=draft??currentEntry(), source=draft?.selection??selectionAnchor();
    if (!target?.writable || !source || entry!==draft || writing || composing || wizardSheet || print) return;
    const control=draft?.input;
    const start=control?.selectionStart??0,end=control?.selectionEnd??0;
    const leading=control?.value.slice(0,start).trimEnd()??'';
    const separator=/[\p{L}\p{N}_)"\]]$/u.test(leading)?'+':'';
    wizardSheet=target.sheetId;
    openSheetFunctionWizard({
      label,signal:options.signal,...optionalField('category', category),...optionalField('initialName', initialName),
      ...optionalField('range', selectedRanges[0]),
      formula:!draft && !category && !initialName && cells.get(target.cell)?.formula ? target.original : '',
      preview:(formula,args,signal)=>options.read({view:'formula-preview',sheet:target.sheetId,cell:target.cell,formula,args},signal),
      pick(callback) {
        pickRange=callback;
        if (!callback) restoreSelection(source);
      },
      done(formula) {
        wizardSheet=undefined;
        pickRange=undefined;
        restoreSelection(source);
        if (draft && control) {
          if (entry!==draft) return;
          control.focus({preventScroll:true});
          control.setSelectionRange(start,end);
          if (formula) {
            const value=separator+showFormula(formula,source.active).replace(/^=/u,'');
            control.setRangeText(value,start,end,'end');
            control.dispatchEvent(new InputEvent('input',{bubbles:true,inputType:'insertText',data:value}));
          }
          updateFormula();
          return;
        }
        if (!formula) { focusGrid(); return }
        startEntry(formulaBar,showFormula(formula,source.active));
        submitEntry(true);
      },
    });
  }
  root.addEventListener('keydown',event=>{
    if (event.key==='F7' && !event.shiftKey && !event.ctrlKey && !event.metaKey && !event.altKey && !entry && !wizardSheet
        && options.editable && options.spell && latestSelection && !event.isComposing
        && (event.target===cellInput||!(event.target instanceof Element && event.target.closest('input,textarea,[contenteditable=true]')))) {
      event.preventDefault();
      event.stopPropagation();
      if(!event.repeat)options.spell(formulaBar,latestSelection);
      return;
    }
    if (event.shiftKey && event.key==='F3' && !event.ctrlKey && !event.metaKey && !event.altKey && !entry && options.editable) {
      event.preventDefault();
      event.stopPropagation();
      insertFunction();
    }
  },{capture:true,signal:options.signal});

  function startEntry(control: HTMLTextAreaElement, seed?: string, caret?: number, autoSumName?: string): void {
    const target = currentEntry();
    const selection = selectionAnchor();
    if (!target?.writable || !selection || entry || writing || wizardSheet) return;
    const cell=cells.get(target.cell);
    if (seed===undefined&&cell&&numericText(cell)) {
      if(control===formulaBar)target.original="'"+target.original;
      else target.textOnly=true;
    }
    entry = { ...target, selection, input: control,...optionalField('autoSumName', autoSumName), mode: seed === '' && control === cellInput ? 'input' : 'edit' };
    if (group.has(target.sheetId)) entry.groupedSheets = [...group].filter(id=>id!==target.sheetId);
    closeQuickFormat?.();
    if (control === cellInput) revealActiveCell();
    const value = seed ?? (cells.get(target.cell)?.formula ? showFormula(target.original, selection.active) : target.original);
    control.value = value;
    if (seed === undefined && cells.get(target.cell)?.richText) {
      entry.richText = { text:control.value, edits:[] };
      entry.textOnly = true;
    }
    control.setSelectionRange(caret ?? value.length, caret ?? value.length);
    syncEntryInput(entry);
    control.focus({ preventScroll: true });
    updateFormula();
  }
  function clearEntry(draft: CellDraft, selection: SheetViewAnchor): void {
    if (entry !== draft) return;
    completion?.resetPairs();
    entry = point = formulaDrag = undefined;
    cellInput.value = '';
    restoreSelection(selection);
    updateFormula();
    focusGrid();
  }
  function finishEntry(commit: boolean, destination?: SheetViewAnchor): Promise<void> | undefined {
    const draft = entry;
    if (writing) return pendingEntry;
    if (!draft || composing) return;
    const after = destination ?? draft.selection;
    trackRichInput(draft);
    const edited = draft.input.value;
    const value = useR1C1 && !draft.textOnly ? readR1C1Formula(edited, draft.selection.active) : edited;
    if (!commit || value === draft.original.replace(/\r\n?/gu, '\n') && !(draft.groupedSheets?.length && draft.inputTouched)) {
      clearEntry(draft, commit ? after : draft.selection);
      return;
    }
    if (!draft.textOnly && value.startsWith('=')) {
      const issue = diagnoseXlsxFormula(value).diagnostics[0];
      if (issue) {
        const offset = issue.offset;
        draft.formulaIssue = offset>=value.trimEnd().length
          ? label('公式尚未完成','Formula is incomplete')
          : label('公式语法错误，位置 '+(offset+1),'Formula syntax error at position '+(offset+1));
        point = formulaDrag = undefined;
        restoreSelection(draft.selection);
        draft.input.focus({preventScroll:true});
        const position = useR1C1 ? edited.length : Math.min(edited.length,offset);
        draft.input.setSelectionRange(position,position);
        syncEntryInput(draft);
        updateFormula();
        app.alert(draft.formulaIssue);
        return;
      }
    }
    writing = true;
    updateFormula();
    activePane?.scroller.focus({ preventScroll: true });
    const calendarOrder=cells.get(draft.cell)?.temporal && /^\d{4}[./-]/u.test(value) ? 'year-month-day' : dateOrder;
    const pending = options.commit(draft.sheetId, draft.cell, value, calendarOrder, omitUndefined({
      before: draft.selection, after, revision: options.revision, numberFormat: draft.numberFormat,
      textOnly: draft.textOnly || !draft.numeric && longDigitString(value),
      richTextEdits: draft.richText?.edits, groupedSheets:draft.groupedSheets,
    })).then(result => {
      if(result==='applied'&&!draft.textOnly){
        const name=/^=([A-Z][A-Z0-9._]*)\s*\(/iu.exec(value)?.[1];
        if(name)rememberFunction(functionName(name));
      }
      writing = false;
      pendingEntry = undefined;
      if (options.signal.aborted || entry !== draft) return;
      if (result !== 'retry') clearEntry(draft, result === 'applied' ? after : draft.selection);
      else recoverEntry(draft);
    }, (error: unknown) => {
      writing = false;
      pendingEntry = undefined;
      if (!options.signal.aborted && entry === draft) recoverEntry(draft);
      throw error;
    });
    pendingEntry = pending;
    return pending;
  }
  function recoverEntry(draft: CellDraft): void {
    point = formulaDrag = undefined;
    restoreSelection(draft.selection);
    updateFormula();
    draft.input.focus({ preventScroll: true });
    draft.input.select();
  }
  function submitEntry(commit: boolean, destination?: SheetViewAnchor): void {
    const pending = finishEntry(commit, destination);
    if (pending) app.act(() => pending);
  }

  function selectedDimensions(axis: 'row'|'column', includeCells: boolean): SheetAxisSpan[] {
    const other = axis === 'row' ? 'column' : 'row';
    const length = axis === 'row' ? sheetLimits.rows : sheetLimits.columns;
    const across = axis === 'row' ? sheetLimits.columns : sheetLimits.rows;
    return selectionAreas().flatMap(({start,end})=>{
      const wholeBand = start[other]===1 && end[other]===across;
      const finiteSpan = includeCells && (start[axis]!==1 || end[axis]!==length);
      return wholeBand || finiteSpan ? [{min:start[axis],max:end[axis]}] : [];
    });
  }
  function dimensionSpans(axis: 'row'|'column', index: number, includeCells = false): SheetAxisSpan[] {
    const spans = selectedDimensions(axis,includeCells);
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
    if (headingStrip.hidden || headingStrip.querySelector(':scope > [data-resizing]')) return;
    const selectedTable = horizontal && pane===activePane ? activeStructuredTable() : undefined;
    const frozen = frozenPanes().row;
    const sticky = selectedTable && selectedTable.table.headerRowCount && selectedTable.bounds.start.row>frozen
      && scrollY(pane)+axes.rows.offset(frozen+1)>=axes.rows.offset(selectedTable.bounds.start.row+1) ? selectedTable : undefined;
    const nodes = (entries: GridItem[], pinned: boolean) => entries.map(item => {
      const axis = horizontal ? axes.columns : axes.rows;
      const title = horizontal ? pane.headingWidth : pane.headingHeight;
      const scroll = horizontal ? scrollX(pane) : scrollY(pane);
      const heading = horizontal ? columnCaption(item.index) : String(item.index);
      const node = element('span', pinned ? 'worksheet-fixed-heading' : '', heading);
      const tableColumn = sticky?.table.columns[item.index-(sticky?.bounds.start.column ?? 1)];
      if (sticky && tableColumn && current) {
        node.dataset.tableHeader = sticky.table.id;
        node.title = sticky.table.displayName+' · '+tableColumn.name;
        node.replaceChildren(element('span','worksheet-table-heading-name',tableColumn.name));
        const filter = gridFilter(current.sheet,item.index,sticky.table);
        if (filter) node.append(filter);
      }
      const offset = axis.offset(item.index);
      node.dataset.index = String(item.index);
      node.style[horizontal ? 'insetInlineStart' : 'top'] = offset + title - (pinned ? 0 : scroll) + 'px';
      node.style[horizontal ? 'width' : 'height'] = item.size + 'px';
      const sheet = current?.sheet;
      const kind = horizontal ? 'column' : 'row';
      node.dataset.axis = kind;
      node.addEventListener('pointerdown', event => {
        if (!(event.target instanceof Element)) return;
        if (event.button !== 0 || event.target.closest('button')) return;
        event.preventDefault();
        if (writing || composing || cellDrag || rangeDrag || fillDrag) return;
        activePane = pane;
        const hadDraft = Boolean(entry);
        selectGridAxis(kind, item.index, event.shiftKey, event.metaKey || event.ctrlKey);
        if (hadDraft) return;
        if (!event.metaKey && !event.ctrlKey) axisDrag = { pointer:event.pointerId,kind,index:item.index };
        focusGrid();
      });
      if (!sheet) return node;
      const headerSelection = (event:MouseEvent) => {
        event.preventDefault();
        if (entry || writing || composing || cellDrag || rangeDrag || fillDrag) return;
        activePane = pane;
        // A single active cell is not an explicit axis selection. Keep existing
        // multi-cell and disjoint selections when the heading belongs to them.
        const singleCell = selectedRanges.length === 1 && !itemAt(selectedRanges, 0).includes(':');
        if (singleCell || !selectedDimensions(kind,true).some(({min,max})=>item.index>=min && item.index<=max)) {
          selectGridAxis(kind,item.index);
        }
        focusGrid();
        return dimensionSpans(kind,item.index,true);
      };
      const pictureItems = (spans:SheetAxisSpan[]):MenuAction[] => {
        if (!options.pictureMenu) return [];
        const ranges=spans.map(({min,max})=>horizontal?sheetColumn(min)+':'+sheetColumn(max):min+':'+max);
        return [{...options.pictureMenu(sheet.id,ranges),separated:true}];
      };
      if (!resizeGrip || !changeAxis) {
        if (options.pictureMenu) node.addEventListener('contextmenu',event=>{
          const selected=headerSelection(event);
          if (selected) app.popups.menu(cursor(event),pictureItems(selected));
        });
        return node;
      }
      const protectedSheet = sheet.protection?.sheet === true;
      const mayFormat = !protectedSheet || (horizontal ? sheet.protection?.formatColumns : sheet.protection?.formatRows) === false;
      if (!mayFormat) node.title = label('工作表保护已禁止调整尺寸', 'Worksheet protection prevents resizing');
      const spans = () => dimensionSpans(kind,item.index);
      const combine = (commands: SingleEdit[]): SpreadsheetEdit => commands.length === 1 ? itemAt(commands, 0) : { kind:'document.batch',commands };
      const fit = () => {
        const axesToFit = dimensionSpans(kind,item.index,true);
        app.act(() => changeAxis(combine(axesToFit.map(({min,max}) => sheetAxisFit(sheet.id,kind,min,max)))));
      };
      if (mayFormat) node.append(resizeGrip(horizontal ? label(`调整 ${heading} 列宽`, `Resize column ${heading}`)
        : label(`调整第 ${heading} 行高度`, `Resize row ${heading}`),
        node, sheet.id, kind, item.index, item.size, axis.size(nextVisible(axis,item.index,1,horizontal ? sheetLimits.columns : sheetLimits.rows)),
        screenMetrics.layout?.columnDigitWidth ?? 7, fit, spans, screenMetrics.scale));
      const visibility = (start: number, end: number, hidden: boolean) => {
        app.act(() => changeAxis(sheetAxisVisibility(sheet.id, kind, start, end, hidden)));
      };
      node.addEventListener('contextmenu', event => {
        const selected = headerSelection(event);
        if (!selected) return;
        const formatIndex = horizontal ? columnCaption : String;
        const scope = selected.map(({min,max})=>min===max ? formatIndex(min) : formatIndex(min)+':'+formatIndex(max)).join(', ');
        const caption = (horizontal ? label('列 ','Columns ') : label('行 ','Rows '))+scope
          +(protectedSheet ? label(' · 工作表受保护',' · Worksheet is protected') : '');
        const width = horizontal ? label('列宽','Column width') : label('行高','Row height');
        const size = horizontal ? sheetColumnFieldWidth(sheet.layout,item.index)
          : !item.size?0:sheet.layout?.rows?.find(row=>row.row===item.index)?.height
            ?? sheet.layout?.defaultRowHeight ?? Number(sheetRowPoints(item.size).toFixed(2));
        const sizeLabel = horizontal ? ['列宽','Column width'] as const : ['行高','Row height'] as const;
        const insertAxis=(before:number,count:number):SingleEdit=>horizontal
            ? {kind:'sheet.insertColumns',sheetId:sheet.id,beforeColumn:before,count}
            : {kind:'sheet.insertRows',sheetId:sheet.id,beforeRow:before,count};
        const structural = (operation: 'insert'|'delete') => app.act(() => changeAxis(combine(selected.slice().reverse().map(({min,max}):SingleEdit=>{
          const count=max-min+1;
          if(operation==='insert')return insertAxis(min,count);
          return horizontal?{kind:'sheet.deleteColumns',sheetId:sheet.id,startColumn:min,count}:
            {kind:'sheet.deleteRows',sheetId:sheet.id,startRow:min,count};
        }))));
        const anchor = cursor(event);
        const toolbar=element('div','worksheet-axis-insert');
        toolbar.setAttribute('role','toolbar');
        toolbar.ariaLabel=horizontal?label('插入列','Insert columns'):label('插入行','Insert rows');
        for(const after of [false,true]){
          const side=horizontal?after?label('向右插入列','Insert columns right'):label('向左插入列','Insert columns left'):
            after?label('向下插入行','Insert rows below'):label('向上插入行','Insert rows above');
          const line=element('div','worksheet-axis-insert-row');
          const count=input(side+label('数量',' count'),'1');
          count.type='number';count.min='1';count.max=String(horizontal?sheetLimits.columns:sheetLimits.rows);
          const perform=()=>{
            if(protectedSheet||!count.reportValidity())return;
            const number=count.valueAsNumber;
            app.popups.closeAll();
            app.act(()=>changeAxis(combine(selected.slice().reverse().map(({min,max})=>insertAxis(after?max+1:min,number)))));

          };
          const less=button(side+label('减少',' decrease'),()=>count.stepDown(),'minus');
          const more=button(side+label('增加',' increase'),()=>count.stepUp(),'plus');
          const apply=button(side,perform,'check');
          count.required=true;
          count.addEventListener('keydown',event=>{if(event.key==='Enter'){event.preventDefault();perform()}});
          for(const control of [less,more,apply,count])control.disabled=protectedSheet;
          line.append(element('span','',side),less,count,more,apply);
          toolbar.append(line);
        }
        const statistics=()=>{
          const ranges=selected.map(({min,max})=>sheetColumn(min)+'1:'+sheetColumn(max)+sheetLimits.rows);
          app.act(async()=>{
            const out=await options.read({view:'selection-summary',sheet:sheet.id,ranges,extrema:true},options.signal);
            if(options.signal.aborted||current?.sheet!==sheet)return;
            const panel=element('div','menu worksheet-column-totals');
            panel.setAttribute('role','dialog');panel.ariaLabel=label('列统计','Column statistics');
            panel.append(element('strong','',panel.ariaLabel+' · '+scope));
            const rows=[['计数','Count','count'],['数值计数','Numeric count','numeric'],['求和','Sum','sum'],
              ['平均值','Average','average'],['最小值','Minimum','minimum'],['最大值','Maximum','maximum']] as const;
            for(const [zh,en,key] of rows){
              const line=element('div','',label(zh,en));
              const value=element('output','',out[key]==null?'—':String(out[key]));
              value.dataset.field=key;line.append(value);panel.append(line);
            }
            if(out.unavailable)panel.append(element('p','',label('未计入待计算的公式','Pending formulas are excluded')));
            panel.append(button(label('关闭','Close'),()=>app.popups.close(true)));
            app.popups.dialog(anchor,panel,()=>focusGrid());
          });
        };
        app.popups.menu(anchor, [{
          icon: 'plus', label: horizontal ? label('插入列','Insert columns') : label('插入行','Insert rows'),
          disabled: protectedSheet, run: () => structural('insert'),
        }, {
          icon: 'trash-2', label: horizontal ? label('删除列','Delete columns') : label('删除行','Delete rows'),
          disabled: protectedSheet, run: () => structural('delete'),
        }, {
          icon: horizontal ? 'move-horizontal' : 'move-vertical', label: width, disabled: !mayFormat, separated:true,
          run: () => app.form(anchor,[{...sheetNumberField(app,'size',sizeLabel,size,{
            minimum:0,maximum:horizontal?255:409.5,increment:horizontal?.25:1,unit:horizontal?['字符','char']:['磅','pt'],
          }),label:width,step:'any'}],
            values => changeAxis(sheetAxisSizes(sheet.id,kind,selected,Number(values.size)))),
        }, {
          icon: horizontal ? 'move-horizontal' : 'move-vertical',
          label: horizontal ? label('按内容调整列宽', 'AutoFit Column Width') : label('按内容调整行高', 'AutoFit Row Height'),
          disabled: !mayFormat, run: fit,
        }, { icon: 'eye-off',shortcut:(mac?'⌘':'Ctrl+')+(horizontal?'0':'9'),label: horizontal ? label('隐藏列', 'Hide columns') : label('隐藏行', 'Hide rows'),
          disabled: !mayFormat, run: () => app.act(() => {
            const edits = selected.flatMap(({min,max}) => {
              const action = sheetAxisVisibility(sheet.id,kind,min,max,true);
              return action.kind === 'document.batch' ? action.commands : [action];
            });
            return changeAxis(combine(edits));
          }),
        }, { icon: 'eye',shortcut:(mac?'⇧⌘':'Ctrl+Shift+')+(horizontal?'0':'9'),label: horizontal ? label('取消隐藏列','Unhide columns') : label('取消隐藏行','Unhide rows'),
          disabled: !mayFormat, run: () => visibility(itemAt(selected, 0).min,itemAt(selected,selected.length-1).max,false),
        }, ...(horizontal?[{label:label('列统计','Column statistics'),icon:'chart-column',run:statistics}]:[]),
          ...pictureItems(selected)], { caption,toolbar });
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
        const reveal = button(caption, () => visibility(first, last, false),
          horizontal?'chevrons-left-right':'chevrons-up-down','worksheet-hidden-axis');
        reveal.dataset.hint = caption;
        reveal.dataset.first = String(first);
        reveal.dataset.last = String(last);
        node.append(reveal);
      }
      return node;
    });
    headingStrip.replaceChildren(...nodes(items, false), ...nodes(fixed, true));
  }

  function makeCell(begin: Address, size: SheetCellSize, merged: boolean): HTMLTableCellElement {
    const id = address(begin);
    const cell = element('td');
    cell.title = cell.dataset.cell = id;
    cell.dataset.row = String(begin.row);
    cell.dataset.column = String(begin.column);
    const source = cells.get(id);
    const model = effectiveView()?.showFormulas && source?.formulaBarValue?.startsWith('=')
      ? omitUndefined({ ...source, value: source.formulaBarValue, textKind: 'string', richText: undefined, cellImage: undefined }) : source;
    const name = useR1C1 ? r1c1Address(begin) : id;
    const messages = describeCell(begin,source);
    cell.setAttribute('aria-label',[current?.sheet.name,name,spokenCellValue(model)].filter(Boolean).join(' · '));
    paintCell(cell, model, begin, size);
    if (!merged) resolveSharedGridBorders(cell,model,begin);
    const difference = differences.get(id);
    if (difference) {
      cell.dataset.sheetDifference = difference;
      const description = difference === 'only-here' ? label('仅此表有内容','Only this sheet contains a value')
        : difference === 'only-other' ? label('仅对照表有内容','Only the other sheet contains a value')
        : label('内容与对照表不同','Content differs from the other sheet');
      const peer = current && options.compareTo?.(current.sheet.id);
      const peerName = peer && available.find(item=>item.sheet.id===peer)?.sheet.name;
      const detail = [description,peerName].filter(Boolean).join(' · ');
      cell.title += ' · ' + detail;
      messages.push(detail);
    }
    if (messages.length) cell.setAttribute('aria-description',messages.join(' · '));
    markTrace(cell, begin);
    return cell;
  }
  function describeCell(position:Address,source:Cell|undefined): string[] {
    const result: string[] = [];
    const merge = mergeAt(position);
    const sheet = current?.sheet;
    if (source?.textKind==='error' && !source.cellImage) result.push(label('计算错误','Calculation error'));
    else if (source?.formula) result.push(calculationPending ? label('公式，待重算','Formula, calculation pending') : label('公式','Formula'));
    if (pivotOwner(position)) result.push(label('透视表结果，使用透视表工具修改','PivotTable result. Use the PivotTable tools to edit.'));
    if (merge) result.push(label('合并区域 ','Merged range ')+formatRange(
      {row:merge.startRow,column:merge.startColumn},{row:merge.endRow,column:merge.endColumn}));
    if (sheet?.protection?.sheet && !sheetCellWritable(true,sheet.protectedRanges ?? [],position.row,position.column,source?.style?.locked!==false)) {
      result.push(label('单元格已锁定','Cell is locked'));
    }
    return result;
  }
  function resolveSharedGridBorders(cell: HTMLTableCellElement, model: Cell | undefined, begin: Address): void {
    const beforeColumn = nextVisible(axes.columns,begin.column,-1,sheetLimits.columns);
    const afterColumn = nextVisible(axes.columns,begin.column,1,sheetLimits.columns);
    const beforeRow = nextVisible(axes.rows,begin.row,-1,sheetLimits.rows);
    const afterRow = nextVisible(axes.rows,begin.row,1,sheetLimits.rows);
    const start = rtl() ? 'borderRight' : 'borderLeft';
    const end = rtl() ? 'borderLeft' : 'borderRight';
    const edges: [Address, SheetBorderSide, SheetBorderSide, boolean][] = [
      [{...begin,column:beforeColumn},start,end,true], [{...begin,column:afterColumn},end,start,false],
      [{...begin,row:beforeRow},'borderTop','borderBottom',true], [{...begin,row:afterRow},'borderBottom','borderTop',false],
    ];
    for (const [neighbor,side,opposite,tie] of edges) {
      if (neighbor.row === begin.row && neighbor.column === begin.column) continue;
      const otherWidth = sheetBorderWidth(cells.get(address(neighbor)),opposite);
      if (!otherWidth || mergeAt(neighbor)) continue;
      const ownWidth = sheetBorderWidth(model,side);
      if (!ownWidth) cell.style[`${side}Color`] = 'transparent';
      else if (otherWidth > ownWidth || tie && otherWidth === ownWidth) cell.style[side] = 'none';
    }
  }
  function bindInlineCheckbox(td:HTMLTableCellElement,position:Address,model:Cell,sheet:Sheet) {
    const box=td.querySelector<HTMLInputElement>('input.worksheet-cell-checkbox');
    if(!box||!changeAxis||!options.editable||print||model.formula||pivotOwner(position)||!selectable(position))return;
    if(!sheetCellWritable(sheet.protection?.sheet===true,sheet.protectedRanges??[],position.row,position.column,model.style?.locked!==false))return;
    box.disabled=false;
    box.ariaLabel=label('单元格复选框','Cell checkbox')+' '+model.ref;
    box.onpointerdown=event=>event.preventDefault();
    box.onclick=event=>{
      // The next AST revision owns both the boolean and the check mark.
      event.preventDefault();
      event.stopPropagation();
      if(entry||writing||composing||!box.isConnected||sheet!==current?.sheet)return;
      const pane=paneAt(td);
      if(!pane)return;
      activePane=pane;
      choose(position);
      focusGrid();
      if(!writable())return;
      app.act(()=>changeAxis({kind:'sheet.setCellCheckbox',sheetId:sheet.id,cell:model.ref,checked:model.cellControl?.checked!==true}));
    };
  }
  function paintCell(td: HTMLTableCellElement, model: Cell | undefined, position: Address, size: SheetCellSize): void {
    const sheet = current?.sheet;
    const member = sheet?.tables?.flatMap(table=>{
      const bounds=sheetRange(table.range);
      return bounds && selectionContains(bounds,position.row,position.column) ? [{table,bounds}] : [];
    })[0];
    const header = member?.table.headerRowCount && position.row===member.bounds.start.row ? member.table : undefined;
    const totals = member?.table.totalsRowShown && member.table.totalsRowCount===1 && position.row===member.bounds.end.row
      ? member : undefined;
    const pivot=sheet?.pivotReports?.find(report=>{
      const box=sheetRange(stringValue(report.reference));
      return box&&position.column>=box.start.column&&position.column<=box.end.column&&
        position.row>=box.start.row&&position.row<box.start.row+Number(report.location?.firstDataRow);
    });
    const bounds=pivot&&sheetRange(stringValue(pivot.reference));
    const field=pivot&&bounds?(position.column===bounds.start.column&&position.row===bounds.start.row+Number(pivot.location?.firstDataRow)-1?pivot.rowField:
      position.column===bounds.start.column+Number(pivot.location?.firstDataColumn)&&position.row===bounds.start.row?pivot.columnField:undefined):undefined;
    const show=field!=null&&pivot?.showHeaders!==false;
    td.toggleAttribute('data-pivot-hidden-caption',field!=null&&!show);
    const page=sheet?.pivotReports?.some(report=>{
      if(!report.localQuery||report.pageField==null)return false;
      const area=report.reference&&sheetRange(report.reference);
      return area&&position.row===area.start.row-2&&position.column===area.start.column+1;
    });
    const control = sheet && (page?queryFilter(sheet,position):show?pivotFilter(sheet,position,field):header ? gridFilter(sheet,position.column,header)
      : position.row===worksheetFilterRange?.start.row && position.column>=worksheetFilterRange.start.column
        && position.column<=worksheetFilterRange.end.column ? gridFilter(sheet,position.column)
        : totals ? tableTotalControl(sheet,totals.table,position.column-totals.bounds.start.column) : undefined);
    td.toggleAttribute('data-filter-header',Boolean(control));
    td.toggleAttribute('data-table-total',Boolean(totals));
    const group = paintSheetPivotCell(td,position,pivotPresentation,label,sheet && changeAxis && !sheet.protection?.sheet
      ? (source,collapsed)=>app.act(()=>changeAxis({kind:'sheet.setPivotGroupCollapsed',sheetId:sheet.id,
        pivotId:source.pivotId,rowIndex:source.rowIndex,collapsed})) : undefined);
    const named = model?.dataType?.icon;
    const typeIcon = named && !model?.cellImage && (effectiveView()?.showDataTypeIcons ?? named.visible);
    const reserved = (control ? 20 : 0) + (group ? 16 : 0) + (typeIcon ? 16 : 0);
    let textWidth=Math.max(1,size.width-reserved);
    if(model?.style?.horizontalMode==='centerContinuous'&&model.occupied&&!effectiveView()?.showFormulas){
      for(let col=position.column+1;col<=sheetLimits.columns;col++){
        const next=cells.get(sheetColumn(col)+position.row);
        if(!next||next.occupied||next.style?.horizontalMode!=='centerContinuous'||
          sheet?.merges?.some(m=>m.startColumn===col&&position.row>=m.startRow&&position.row<=m.endRow))break;
        textWidth+=axes.columns.size(col);
      }
    }
    applySheetCell(td,model,{...size,width:textWidth});
    if(model?.cellControl && sheet)bindInlineCheckbox(td,position,model,sheet);
    if (group) td.append(group);
    if (typeIcon) {
      const badge = element('span','worksheet-data-type-icon');
      badge.title = [label('数据类型','Data type'),model?.dataType?.type,named.value].filter(Boolean).join(' · ');
      badge.setAttribute('role','img');
      badge.setAttribute('aria-label',badge.title);
      badge.append(icon(/geography|location|country|city/i.test(named.value) ? 'globe' : 'table-2'));
      td.append(badge);
    }
    if (sheet && model && !model.cellImage && (model.textKind==='error'||!print&&numericText(model))) {
      paintErrorIndicator(td,sheet,model,position);
    }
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
    if (model?.calculationIssue && !model.offlineFormula) {
      const issue = model.calculationIssue;
      const marker = element('span','worksheet-formula-source-status sheet-calculation-issue');
      marker.dataset.hint = marker.title = issueLabel(issue);
      marker.dataset.formulaCacheState = issue.state;
      if (issue.state==='pending') marker.dataset.caption=label('未算','Pending');
      marker.setAttribute('role','img');
      marker.setAttribute('aria-label',marker.title);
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
      if (model.cellImage.displayMode!==undefined) image.style.objectFit = model.cellImage.displayMode===0 ? 'none' : 'scale-down';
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
            if (!(event.currentTarget instanceof HTMLElement)) return;
            app.popups.menu(event.currentTarget, [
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
        if (sheet && link.ref && options.editHyperlink) td.addEventListener('contextmenu',event=>{
          if (!(event.target instanceof Element)) return;
          if (entry || composing || writing || event.target.closest('input,textarea,.worksheet-review-marker,.worksheet-filter-button')) return;
          event.preventDefault();
          event.stopPropagation();
          choose(position,true);
          focusGrid();
          const anchor = cursor(event);
          app.popups.menu(anchor,[
            {label:label('打开链接','Open link'),icon:'open',disabled:marker.disabled,run:()=>marker.click()},
            {label:label('编辑链接','Edit link'),icon:'pencil',disabled:sheet.protection?.sheet===true,
              run:()=>options.editHyperlink?.(anchor,sheet.id,link.ref??'',link)},
          ]);
        });
      }
    }
    const reference = address(position);
    const source = sparklines.get(reference);
    const sparkline = source && paintWorksheetSparkline(source, size.width, size.height);
    if (sparkline) td.append(sparkline);
    const review = reviewMarks.get(reference);
    if (sheet && review && options.openAnnotation) {
      const note = review.kind==='note';
      const marker = button(label(note ? '备注' : '批注', note ? 'Note' : 'Comment')
        + ' ' + reference, event => {
        event.stopPropagation();
        reviewBubbles.hover();
        choose(position, true);
        if (!(event.currentTarget instanceof HTMLElement)) return;
        options.openAnnotation?.(event.currentTarget, sheet.id, reference);
      }, undefined, 'worksheet-review-marker');
      marker.textContent = '';
      marker.dataset.annotation = review.kind;
      marker.addEventListener('pointerenter',event=>{
        if (!event.buttons && event.pointerType!=='touch' && !entry) reviewBubbles.hover(reference);
      });
      marker.addEventListener('pointerleave',()=>reviewBubbles.hover());
      marker.addEventListener('focus',()=>{ if (!entry) reviewBubbles.hover(reference) });
      marker.addEventListener('blur',()=>reviewBubbles.hover());
      marker.addEventListener('contextmenu',event=>{
        if (writing || composing || entry) return;
        event.preventDefault();
        event.stopPropagation();
        reviewBubbles.hover();
        const read = {label:label(note ? '查看备注' : '查看批注',note ? 'Show note details' : 'Show comment details'),icon:'message-square',
          run:()=>{ choose(position,true); options.openAnnotation?.(marker,sheet.id,reference) }};
        const canChange = note && !review.readOnly && changeAxis && (!sheet.protection?.sheet || sheet.protection.objects===false);
        app.popups.menu(cursor(event),canChange ? [read,{
          label:review.visible ? label('隐藏备注','Hide note') : label('显示备注','Show note'),icon:review.visible ? 'eye-off' : 'eye',
          run:()=>app.act(()=>changeAxis({kind:'sheet.setCommentLayout',sheetId:sheet.id,cell:reference,...optionalField('noteId',review.id),visible:!review.visible})),
        },{label:label('调整备注位置与大小','Adjust note position and size'),icon:'move',run:()=>reviewBubbles.layout(reference)}] : [read]);
      });
      td.append(marker);
    }
    if (control) td.append(control);
    markConditionalPreview(td, position, model);
    markFormatPreview(td,position,model);
    markChartRanges(td,position);
    markFormulaReference(td);
  }
  function queryFilter(sheet:Sheet,position:Address){
    const control=button(label('报表筛选','Report filter'),event=>{
      event.stopPropagation();
      if(!changeAxis||sheet.protection?.sheet)return;
      const sheetId=sheet.id,cell=address(position);
      openQueryPivotFilter(app,control,signal=>options.read({view:'pivotRevision',sheetId,cell},signal).then(queryReport),
        async(report,fields)=>{await changeAxis({kind:'sheet.revisePivotFields',sheetId,pivotId:report.id,
          queryFields:{...fields,digest:report.digest}})});
    },'chevron-down','worksheet-pivot-filter');
    control.disabled=!changeAxis||!!sheet.protection?.sheet;
    return control;
  }
  function pivotFilter(sheet:Sheet,position:Address,field:number){
    const control=button(label('透视字段筛选','Pivot field filter'),event=>{
      event.stopPropagation();
      if(!changeAxis||sheet.protection?.sheet)return;
      const cell=address(position);
      openSheetPivotFieldFilter(app,control,{sheet:sheet.id,cell,range:cell,row:position.row,column:position.column,
        endRow:position.row,endColumn:position.column,value:''},options.read,async command=>{await changeAxis(command)},field);
    },'chevron-down','worksheet-pivot-filter');
    control.disabled=!changeAxis||!!sheet.protection?.sheet;
    return control;
  }
  function gridFilter(sheet:Sheet,column:number,table?:SheetTable): HTMLElement | undefined {
    const filter = table ? table.filter : sheet.autoFilter;
    const range = filter?.reference && sheetRange(filter.reference);
    if (!filter || !range || column<range.start.column || column>range.end.column) return;
    const sort = table?.sortState ?? filter.sortState ?? (table ? undefined : sheet.sortState);
    const scope = sort && !sort.columnSort && sheetRange(sort.reference);
    const ordered = sort && scope && scope.start.column===range.start.column && scope.end.column===range.end.column
      && scope.start.row>=range.start.row && scope.start.row<=range.start.row+1 && scope.end.row===range.end.row
      ? sort.conditions.find(condition=>sheetRange(condition.reference)?.start.column===column) : undefined;
    const columnId = column-range.start.column;
    const control = worksheetFilterControl(app,sheet.id,filter,column,columnId,changeAxis ? {
      values:async signal=>readFilterChoices(await options.read({view:'filter-values',sheet:sheet.id,columnId,...(table ? {tableId:table.id} : {})},
        AbortSignal.any([signal,options.signal]))),
      dispatch:changeAxis,sortAllowed:!sheet.protection?.sheet || sheet.protection.sort===false,
      filterAllowed:!sheet.protection?.sheet || sheet.protection.autoFilter===false,...optionalField('tableId', table?.id),
    } : undefined,ordered ? ordered.descending ? 'descending' : 'ascending' : undefined);
    if (table && control) {
      control.dataset.tableFilter = table.id;
      control.addEventListener('contextmenu',event=>event.stopPropagation());
    }
    return control;
  }
  function tableTotalControl(sheet:Sheet,table:SheetTable,column:number): HTMLElement | undefined {
    if (!changeAxis || sheet.protection?.sheet) return;
    const item = table.columns[column];
    if (!item) return;
    const caption = label('汇总方式 ','Total function ')+item.name;
    const actions = [
      ['none','无','None'],['average','平均值','Average'],['count','计数','Count'],
      ['countNums','数值计数','Count numbers'],['max','最大值','Maximum'],['min','最小值','Minimum'],['sum','求和','Sum'],
      ['stdDev','标准差','Standard deviation'],['var','方差','Variance'],
    ] as const;
    const control = button(caption,()=>app.popups.menu(control,actions.map(([value,zh,en])=>({
      label:label(zh,en),checked:(item.totalsRowFunction ?? 'none')===value,run:()=>app.act(()=>changeAxis({
        kind:'sheet.manageStructuredTable',action:'total-function',sheetId:sheet.id,tableId:table.id,column,function:value,
      })),
    })),{caption}), 'chevron-down','worksheet-filter-button worksheet-table-total-button');
    control.setAttribute('aria-haspopup','menu');
    return control;
  }
  function paintErrorIndicator(node:HTMLTableCellElement,sheet:Sheet,model:Cell,position:Address): void {
    const stored=model.textKind==='text';
    const flag=stored?'numberStoredAsText':'evalError';
    if (sheet.ignoredErrors?.some(rule=>rule[flag] && rule.ranges.some(ref=>{
      const bounds=sheetRange(ref);
      return bounds && selectionContains(bounds,position.row,position.column);
    }))) return;
    const code = stored?'numberStoredAsText':scalar(model.value);
    const descriptions:Record<string,string> = {
      numberStoredAsText:label('数字以文本形式存储','Number stored as text'),
      '#DIV/0!':label('公式除以零或空白值','The formula divides by zero or a blank value'),
      '#VALUE!':label('公式遇到不支持的值类型','The formula encountered an unsupported value type'),
      '#REF!':label('公式引用的位置无效','The formula points to an invalid reference'),
      '#N/A':label('公式找不到所需值','The formula could not find a required value'),
      '#NAME?':label('公式中的名称无法识别','A name in the formula is unrecognized'),
      '#NUM!':label('计算结果超出数值范围','The calculation is outside the numeric range'),
      '#SPILL!':label('数组结果无法放入目标区域','The array result cannot fit in its destination'),
    };
    const description=descriptions[code] ?? label('请检查当前单元格的值和公式','Review the value and formula for this cell');
    const caption = stored?description+' · '+model.ref:label('检查单元格错误 ','Inspect cell error ')+model.ref+' · '+code;
    const marker = button(caption,()=>{
      if (entry || writing || composing || current?.sheet.id!==sheet.id) return;
      const edit = changeAxis && !sheet.protection?.sheet;
      app.popups.menu(marker,[
        {label:description,icon:'circle-alert',disabled:true,run:()=>{}},
        ...(edit && stored && scalar(model.value).replace(/[^0-9]/gu,'').length<=15&&Number.isFinite(Number(model.value)) ? [{
          label:label('转换为数字','Convert to number'),icon:'hash',
          run:()=>app.act(()=>changeAxis({kind:'sheet.setCell',sheet:sheet.id,cell:model.ref,value:Number(model.value)})),
        }] : []),
        ...(edit ? [{
          label: label('编辑单元格','Edit cell'),icon:'pencil',run:()=>{ choose(position,true); startEntry(cellInput) },
        },{
          label: label('忽略此错误检查','Ignore this error check'),icon:'eye-off',
          run:()=>app.act(()=>changeAxis({kind:'sheet.setIgnoredErrors',sheetId:sheet.id,
            errors:[...(sheet.ignoredErrors ?? []),{ranges:[model.ref],[flag]:true}]})),
        }] : []),
      ],{caption,restoreFocus:marker});
    },undefined,'worksheet-error-check');
    marker.replaceChildren();
    marker.dataset.errorCode = code;
    marker.setAttribute('aria-haspopup','menu');
    marker.setAttribute('aria-description',description);
    node.append(marker);
  }
  function markFormatPreview(node:HTMLTableCellElement,position:Address,model?:Cell): void {
    node.querySelector(':scope > .worksheet-style-preview')?.remove();
    const preview = formatPreview;
    const merged = anchoredMerges.get(node.dataset.cell ?? '');
    const covered = preview && preview.sheet===current?.sheet.id && preview.ranges.some(range=>merged
      ? intersectsSheetMerge(merged,range.start.row,range.start.column,range.end.row,range.end.column)
      : selectionContains(range,position.row,position.column));
    const source = node.querySelector<HTMLElement>(':scope > .worksheet-cell-content');
    source?.classList.toggle('worksheet-preview-original',Boolean(covered && !model?.cellImage));
    if (!covered || !source || model?.cellImage) return;
    const measured = (axis:Axis,start:number,end:number)=>{
      return axis.offset(end+1)-axis.offset(start);
    };
    const reserved = (node.hasAttribute('data-filter-header') ? 20 : 0)+(node.hasAttribute('data-pivot-group') ? 16 : 0);
    const width = measured(axes.columns,position.column,merged?.endColumn ?? position.column)-reserved;
    const height = measured(axes.rows,position.row,merged?.endRow ?? position.row);
    const draft = element('td');
    const cell = model ?? {...position,ref:address(position)};
    applySheetCell(draft,{...cell,style:{...model?.style,...preview.paint}}, {width:Math.max(1,width),height});
    const layer = draft.querySelector<HTMLElement>(':scope > .worksheet-cell-content');
    if(!layer)return;
    const editsFill = 'backgroundColor' in preview.paint || 'backgroundImage' in preview.paint;
    if (editsFill) {
      layer.style.backgroundColor = draft.style.backgroundColor || 'var(--sheet-surface)';
      layer.style.backgroundImage = draft.style.backgroundImage;
    }
    for (const side of ['borderTop','borderRight','borderBottom','borderLeft'] as const) {
      if (preview.paint[side]) layer.style[side] = draft.style[side];
    }
    layer.classList.add('worksheet-style-preview');
    layer.setAttribute('aria-hidden','true');
    source.after(layer);
  }
  function markConditionalPreview(node: HTMLElement, position: Address, model?: Cell): void {
    const marker = conditionalPreview;
    const covered = marker && marker.sheetId === current?.sheet.id && marker.ranges.some(range =>
      position.row >= range.start.row && position.row <= range.end.row
      && position.column >= range.start.column && position.column <= range.end.column);
    node.querySelector(':scope > .worksheet-rule-sample')?.remove();
    if (!covered) { delete node.dataset.conditionalPreview; return }
    if(marker.preset) {
      const {operator,formulas,differentialStyle}=marker.preset;
      const value=Number(model?.rawValue),threshold=Number(formulas[0]);
      const scale=marker.preset.previewScale;
      if (scale) {
        const numeric=(model?.textKind==='number'||model?.textKind==='date')&&Number.isFinite(value);
        node.dataset.conditionalPreview=numeric?'applied':'covered';
        if(!numeric)return;
        const tint=element('span','worksheet-rule-sample');
        const kind=marker.preset.type;
        const {low,high}=scale;
        const ratio=high===low?1:Math.min(1,Math.max(0,(value-low)/(high-low)));
        if(kind==='colorScale') {
          const portion=high===low?0:ratio*100;
          tint.style.backgroundColor='color-mix(in srgb,#4bb389 '+portion+'%,#fee68c)';
        } else if(kind==='dataBar') {
          paintConditionalVisual(tint,{kind,color:'#4472C4',percentage:10+80*ratio,showValue:true},1);
        } else {
          paintConditionalVisual(tint,{kind:'iconSet',iconSet:'3TrafficLights1',iconIndex:ratio>=.67?2:ratio>=.33?1:0,
            iconCount:3,showValue:true},1);
        }
        node.append(tint);
        return;
      }
      const applied=model?.textKind==='number' && (operator==='greaterThan'?value>threshold:operator==='lessThan'?value<threshold:value===threshold);
      node.dataset.conditionalPreview=applied?'applied':'covered';
      if(applied) {
        const tint=element('span','worksheet-rule-sample');
        tint.style.backgroundColor=differentialStyle?.fill?.foreground?.rgb??'';
        node.append(tint);
      }
      return;
    }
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
  function paintTraceNavigation(): void {
    const trace = !print && traces.find(trace=>trace.source.sheetId===current?.sheet.id || trace.sheetId===current?.sheet.id);
    traceNavigation.hidden = !trace;
    traceNavigation.replaceChildren();
    if (!trace) return;
    const source = available.find(item=>item.sheet.id===trace.source.sheetId);
    const sourceName = (source?.sheet.name ?? '')+'!'+trace.source.cell;
    traceNavigation.append(button(label('返回追踪源格 ','Return to trace source ')+sourceName,
      ()=>locate(trace.source.sheetId,trace.source.cell),'corner-up-left'),
    button(label('清除公式追踪','Clear tracing'),()=>options.clearTrace?.(),'x'));
  }
  function paintTraceArrows(pane:GridPane): void {
    pane.traceLayer.replaceChildren();
    const marks = traces.filter(trace=>trace.source.sheetId===current?.sheet.id);
    if (!marks.length) return;
    const frame = pane.frame.getBoundingClientRect();
    if (!frame.width || !frame.height) return;
    const scale = frame.width/Math.max(1,pane.frame.offsetWidth);
    const center = (ref:string)=>{
      const bounds = [...pane.scroller.querySelectorAll<HTMLElement>('td[data-cell="'+CSS.escape(ref)+'"]')]
        .map(node=>node.getBoundingClientRect()).find(rect=>rect.left+rect.width/2>=frame.left && rect.right-rect.width/2<=frame.right
          && rect.top+rect.height/2>=frame.top && rect.bottom-rect.height/2<=frame.bottom);
      return bounds && {x:(bounds.left+bounds.width/2-frame.left)/scale,y:(bounds.top+bounds.height/2-frame.top)/scale};
    };
    for (const trace of marks.slice(0,32)) {
      const from = center(trace.source.cell);
      if (!from) continue;
      const external = trace.sheetId!==trace.source.sheetId;
      const to = external ? {x:from.x+(rtl()?-32:32),y:from.y-14}
        : center(address({row:trace.top,column:trace.left}));
      if (!to) continue;
      const start = trace.kind==='precedents' && !external ? to : from;
      const end = start===from ? to : from;
      const dx=end.x-start.x,dy=end.y-start.y,span=Math.hypot(dx,dy);
      if (span<3) continue;
      const line = element('span','worksheet-trace-arrow');
      line.dataset.direction = trace.kind;
      line.toggleAttribute('data-other-sheet',external);
      Object.assign(line.style,{left:start.x+'px',top:start.y+'px',width:span+'px',transform:`rotate(${Math.atan2(dy,dx)}rad)`});
      pane.traceLayer.append(line);
    }
  }
  function frozenPanes(): Address {
    const pane = effectiveView()?.pane;
    return pane?.state?.startsWith('frozen') ? { row: pane.ySplit ?? 0, column: pane.xSplit ?? 0 } : { row: 0, column: 0 };
  }
  function tableFor({ rows, columns, fixedRows, fixedColumns }: GridWindow, overlays: ReadonlySet<SheetMerge>): HTMLTableElement {
    const table = element('table', 'grid-table worksheet-window');
    table.setAttribute('aria-label', current?.sheet.name ?? app.tr('worksheet'));
    table.dataset.startRow = String(itemAt(rows, 0).index);
    table.dataset.startColumn = String(itemAt(columns, 0).index);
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
      intersectsSheetMerge(merge, itemAt(rows, 0).index, itemAt(columns, 0).index, itemAt(rows,rows.length-1).index, itemAt(columns,columns.length-1).index)) ?? [];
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
        const size = merge ? {
          width: axes.columns.offset(merge.endColumn + 1) - axes.columns.offset(begin.column),
          height: axes.rows.offset(merge.endRow + 1) - axes.rows.offset(begin.row),
        } : { width: column.size, height: row.size };
        const cell = merge && overlays.has(merge) ? element('td') : makeCell(begin, size, Boolean(merge));
        // A virtual window can start inside a merge. Lay out its contents once
        // in sheet coordinates and let the visible part of the cell clip them.
        if (merge && !overlays.has(merge)) {
          const content = cell.querySelector<HTMLElement>(':scope > .worksheet-cell-content');
          if (content) {
            if (column.index !== begin.column) content.style.insetInlineStart =
              axes.columns.offset(begin.column) - axes.columns.offset(column.index) + 'px';
            if (row.index !== begin.row) content.style.top =
              axes.rows.offset(begin.row) - axes.rows.offset(row.index) + 'px';
            if (mergedColumns?.at(-1)?.index !== merge.endColumn) content.style.inlineSize = Math.max(0, size.width - 1) + 'px';
            if (mergedRows?.at(-1)?.index !== merge.endRow) content.style.height = Math.max(0, size.height - 1) + 'px';
          }
        }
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
    const yOffset = scrollY(pane);
    const x = physicalScrollX(pane), y = pane.scroller.scrollTop;
    const shift = {x:x-xOffset,y:y-yOffset};
    // Scroll limits can change while an async window is loading (e.g. widening
    // the row heading for row 1048576). Position headers from the same final
    // offsets as the mounted tables, even if the window's cell range is unchanged.
    for (const node of pane.columnHeads.querySelectorAll<HTMLElement>(':scope > [data-index]:not(.worksheet-fixed-heading)'))
      node.style.insetInlineStart=axes.columns.offset(Number(node.dataset.index))+pane.headingWidth-xOffset+'px';
    for (const node of pane.rowHeads.querySelectorAll<HTMLElement>(':scope > [data-index]:not(.worksheet-fixed-heading)'))
      node.style.top=axes.rows.offset(Number(node.dataset.index))+pane.headingHeight-yOffset+'px';
    if (pane===activePane && !grid.hidden) tabStrip.updateViewport(pane.scroller.scrollWidth-pane.scroller.clientWidth,x);
    for (const table of pane.tables) {
      table.style.insetInlineStart = axes.columns.offset(Number(table.dataset.startColumn)) + pane.headingWidth
        + (table.hasAttribute('data-fixed-columns') ? x : shift.x) + 'px';
      table.style.top = axes.rows.offset(Number(table.dataset.startRow)) + pane.headingHeight
        + (table.hasAttribute('data-fixed-rows') ? y : shift.y) + 'px';
    }
    positionSheetOverflow(pane.overflow,pane.headingWidth,pane.headingHeight,xOffset,yOffset,shift,
      {width:pane.scroller.clientWidth,height:pane.scroller.clientHeight});
    const frozen = frozenPanes();
    const pinnedLeft = frozen.column ? x+pane.headingWidth+axes.columns.offset(frozen.column+1) : 0;
    const pinnedTop = frozen.row ? y+pane.headingHeight+axes.rows.offset(frozen.row+1) : 0;
    for (const zone of pane.drawingLayer.querySelectorAll<HTMLElement>(':scope > .worksheet-drawing-zone')) {
      const top = zone.hasAttribute('data-fixed-row') ? 0 : pinnedTop;
      const inline = zone.hasAttribute('data-fixed-column') ? 0 : pinnedLeft;
      zone.style.clipPath = top || inline ? `inset(${top}px ${rtl() ? inline : 0}px 0 ${rtl() ? 0 : inline}px)` : '';
    }
    for (const drawing of pane.drawings) {
      drawing.node.style.insetInlineStart = pane.headingWidth+drawing.x+(drawing.fixedColumn ? x : shift.x)+'px';
      drawing.node.style.top = pane.headingHeight+drawing.y+(drawing.fixedRow ? y : shift.y)+'px';
    }
    if (pane.pageBoundaries) positionWorksheetPageBoundaries(pane.pageBoundaries, axes,
      { width:pane.headingWidth+shift.x,height:pane.headingHeight+shift.y },xOffset,yOffset,frozen);
    const span = (axis: Axis, first: number, last: number, split: number, scroll: number) => {
      const start = axis.offset(first) + (first <= split ? scroll : 0);
      let end = axis.offset(last + 1) + (last <= split ? scroll : 0);
      if (first <= split && last > split) end = Math.max(end, axis.offset(split + 1) + scroll);
      return { start, size: Math.max(0, end - start) };
    };
    for (const { merge, table } of pane.mergedTables) {
      const x = span(axes.columns, merge.startColumn, merge.endColumn, frozen.column, xOffset);
      const y = span(axes.rows, merge.startRow, merge.endRow, frozen.row, yOffset);
      table.style.insetInlineStart = x.start + pane.headingWidth + shift.x + 'px';
      table.style.top = y.start + pane.headingHeight + shift.y + 'px';
      table.style.width = x.size + 'px';
      table.style.height = y.size + 'px';
    }
    paintTraceArrows(pane);
  }
  function attachDrawings(pane:GridPane) {
    const layer=pane.drawingLayer;
    if (layer.parentElement!==pane.surface) {
      pane.surface.append(layer);
      // Object construction precedes the asynchronous cell window. Options
      // have a measured position only once the layer is in this pane.
      for(const list of layer.querySelectorAll<HTMLSelectElement>('select[data-first-item]')){
        const first=list.options[0],item=list.options[Number(list.dataset.firstItem)];
        if(first&&item)list.scrollTop=item.offsetTop-first.offsetTop;
      }
    }
  }
  function paint(pane: GridPane, windows: GridWindow[], localCells: Map<string, Cell>, pagination: PageWindow[]): void {
    const frozen = frozenPanes();
    const overlays = new Set(current?.sheet.merges?.filter(merge =>
      (merge.startRow <= frozen.row && merge.endRow > frozen.row || merge.startColumn <= frozen.column && merge.endColumn > frozen.column)
      && windows.some(({ rows, columns }) =>
        intersectsSheetMerge(merge, itemAt(rows, 0).index, itemAt(columns, 0).index, itemAt(rows,rows.length-1).index, itemAt(columns,columns.length-1).index))));
    pane.tables = windows.map(window => tableFor(window, overlays));
    pane.mergedTables = [...overlays].map(merge => {
      const table = element('table', 'grid-table worksheet-window worksheet-cross-merge');
      table.setAttribute('role','table');
      table.setAttribute('aria-label',current?.sheet.name ?? app.tr('worksheet'));
      table.insertRow().append(makeCell({ row: merge.startRow, column: merge.startColumn }, {
        width: axes.columns.offset(merge.endColumn + 1) - axes.columns.offset(merge.startColumn),
        height: axes.rows.offset(merge.endRow + 1) - axes.rows.offset(merge.startRow),
      }, true));
      return { merge, table };
    });
    pane.overflow = effectiveView()?.showFormulas ? [] :
      createSheetOverflow(pane.surface.ownerDocument, localCells.values(), current?.sheet.merges ?? [], axes, frozen, rtl());
    const sheet = current?.sheet;
    const move = showPageBreaks && options.editable && changeAxis && sheet && !sheet.protection?.sheet ? (boundary: SheetPageBoundary, position: number) => {
      if (entry || writing || composing) return;
      const command = moveWorksheetPageBreak(sheet.id, sheet.printSettings, boundary.axis, boundary.position, position);
      if (command) app.act(() => changeAxis(command));
    } : undefined;
    if (!showPageBreaks&&!paperLayout&&sheet?.printArea) {
      const areas=sheet.printArea.split(/,(?=(?:[^']*'[^']*')*[^']*$)/u)
        .map(reference=>sheetRange(reference.slice(reference.lastIndexOf('!')+1).replaceAll('$','')));
      for(const table of [...pane.tables,...pane.mergedTables.map(item=>item.table)]){
        for(const node of table.querySelectorAll<HTMLElement>('td[data-cell]')){
          const row=Number(node.dataset.row),col=Number(node.dataset.column);
          for(const area of areas){
            if(!area||row<area.start.row||row>area.end.row||col<area.start.column||col>area.end.column)continue;
            const sides=[row===area.start.row,col===(rtl()?area.start.column:area.end.column),
              row===area.end.row,col===(rtl()?area.end.column:area.start.column)];
            if(!sides.some(Boolean))continue;
            const edge=element('span','worksheet-print-edge');
            edge.setAttribute('aria-hidden','true');
            edge.style.borderWidth=sides.map(on=>on?'1px':'0').join(' ');
            node.append(edge);
          }
        }
      }
    }
    if (showPageBreaks||pageLines||paperLayout) {
      const pages = pagination.flatMap(item=>item.pages);
      if(showPageBreaks||paperLayout) for (const table of [...pane.tables,...pane.mergedTables.map(item=>item.table)]) {
        for (const node of table.querySelectorAll<HTMLElement>('td[data-cell]')) {
          const row = Number(node.dataset.row), column = Number(node.dataset.column);
          if (pages.some(page=>row>=page.top && row<=page.bottom && column>=page.left && column<=page.right)) continue;
          const shade = element('span','worksheet-print-shade');
          shade.setAttribute('aria-hidden','true');
          node.append(shade);
        }
      }
      pane.pageBoundaries = mountWorksheetPageBoundaries(windows.map((window,index)=>omitUndefined({
        ...itemAt(pagination, index),fixedRows:window.fixedRows,fixedColumns:window.fixedColumns,
      })),axes,rtl(),app.language,move,move ? async (boundary,target,signal)=>{
        if(!sheet)return [];
        const result = await options.read({view:'print-break-preview',sheet:sheet.id,axis:boundary.axis,
          source:boundary.position,target,first:boundary.start,last:boundary.stop},signal);
        return isList(result.pages) ? readPages(result.pages) : [];
      } : undefined);
    } else delete pane.pageBoundaries;
    // Keep the drawing layer mounted so refreshing the grid does not blur an object editor.
    const layer=pane.drawingLayer;
    for (const child of Array.from(pane.surface.children)) if (child!==layer) child.remove();
    attachDrawings(pane);
    layer.before(...pane.tables, ...pane.overflow.map(item => item.element));
    layer.after(...pane.mergedTables.map(entry => entry.table), ...(pane.pageBoundaries ? [pane.pageBoundaries.root] : []));
    if (pendingDrawingFocus && layer.contains(pendingDrawingFocus) && pendingDrawingFocus.isConnected) {
      pendingDrawingFocus.focus({preventScroll:true});
      pendingDrawingFocus=undefined;
    }
    positionTables(pane);
  }
  function windowsFor(pane: GridPane): GridWindow[] {
    const { scroller } = pane;
    if (!scroller.clientWidth || !scroller.clientHeight) return [];
    pane.scaled.style.setProperty('--worksheet-vertical-scrollbar',scroller.offsetWidth-scroller.clientWidth+'px');
    pane.scaled.style.setProperty('--worksheet-horizontal-scrollbar',scroller.offsetHeight-scroller.clientHeight+'px');
    const x = scrollX(pane);
    const y = scrollY(pane);
    const frozen = frozenPanes();
    const freezeBottom = axes.rows.offset(frozen.row + 1);
    const freezeWidth = axes.columns.offset(frozen.column + 1);
    // Cover the full pane, including headers and merged cells spanning a frozen edge.
    // Each edge belongs to the viewport and never scrolls with an individual table.
    pane.scaled.toggleAttribute('data-frozen-columns',freezeWidth>0);
    pane.scaled.toggleAttribute('data-frozen-rows',freezeBottom>0);
    if (freezeWidth) pane.scaled.style.setProperty('--freeze-inline',pane.headingWidth+freezeWidth+'px');
    if (freezeBottom) pane.scaled.style.setProperty('--freeze-block',pane.headingHeight+freezeBottom+'px');
    const rows = axisItems(axes.rows, Math.max(freezeBottom, y - 50), y + scroller.clientHeight + 64);
    const columns = axisItems(axes.columns, Math.max(freezeWidth, x - 64), x + scroller.clientWidth + 100);
    const pinnedRows = freezeBottom ? axisItems(axes.rows, 0, Math.min(freezeBottom, scroller.clientHeight)) : [];
    const pinnedColumns = freezeWidth ? axisItems(axes.columns, 0, Math.min(freezeWidth, scroller.clientWidth)) : [];
    headers(pane, rows, pinnedRows, false);
    headers(pane, columns, pinnedColumns, true);
    pane.rowOutline?.paint({axis:axes.rows,heading:pane.headingHeight,scroll:y,viewport:scroller.clientHeight,frozen:frozen.row});
    pane.columnOutline?.paint({axis:axes.columns,heading:pane.headingWidth,scroll:x,viewport:scroller.clientWidth,frozen:frozen.column});
    positionTables(pane);
    return [
      { rows, columns }, { rows: pinnedRows, columns, fixedRows: true },
      { rows, columns: pinnedColumns, fixedColumns: true }, { rows: pinnedRows, columns: pinnedColumns, fixedRows: true, fixedColumns: true },
    ].filter(window => window.rows.length && window.columns.length);
  }
  function paneTracks(split: number, heading: number): string {
    return split ? `min(${split + heading}px, 76%) minmax(0, 1fr)` : 'minmax(0, 1fr)';
  }
  function fitRowHeadings(): void {
    if (effectiveView()?.showRowColumnHeaders===false) return;
    const last = panes.reduce((row,pane) => Math.max(row,axes.rows.at(scrollY(pane)+pane.scroller.clientHeight)),1);
    const width = worksheetRowHeading(screenMetrics.scale,last,panes.length===1?singleScale:1);
    if (width === liveRowHeadingWidth) return;
    liveRowHeadingWidth = width;
    grid.style.setProperty('--worksheet-row-heading-width',width+'px');
    const view = worksheetPanes(effectiveView(),axes,screenMetrics.scale);
    const heading = width+rowOutlineWidth;
    paneHost.style.gridTemplateColumns = paneTracks(view.x,heading);
    for (const pane of panes) {
      if (pane.columnBand) continue;
      pane.headingWidth = heading;
      pane.surface.style.inlineSize = axes.columns.total + heading + 'px';
      positionTables(pane);
    }
  }
  function changeSplit(axis: 'row'|'column', size: number): void {
    const sheet = current?.sheet;
    const view = effectiveView()?.pane;
    const first = panes[0];
    if (!sheet || !first || view?.state!=='split' || !changeAxis) return;
    const xSplit = axis==='column' ? Math.round(size*15) : view.xSplit ?? 0;
    const ySplit = axis==='row' ? Math.round(size*15) : view.ySplit ?? 0;
    if (xSplit===(view.xSplit ?? 0) && ySplit===(view.ySplit ?? 0)) return;
    rememberGrid();
    const left = axes.columns.at(scrollX(first)+.5);
    const top = axes.rows.at(scrollY(first)+.5);
    const rightPane = panes.find(pane=>pane.columnBand===1);
    const bottomPane = panes.find(pane=>pane.rowBand===1);
    const column = xSplit && rightPane ? axes.columns.at(scrollX(rightPane)+.5) : left;
    const row = ySplit && bottomPane ? axes.rows.at(scrollY(bottomPane)+.5) : top;
    const bottom = Boolean(ySplit && activePane?.rowBand), right = Boolean(xSplit && activePane?.columnBand);
    const name = bottom ? right ? 'bottomRight' : 'bottomLeft' : right ? 'topRight' : 'topLeft';
    app.act(()=>changeAxis({
      kind:'sheet.setViewState',sheetId:sheet.id,workbookViewId:sheet.view?.workbookViewId ?? 0, topLeftCell:address({row:top,column:left}),
      pane:xSplit || ySplit ? {state:'split',xSplit,ySplit,topLeftCell:address({row,column}),activePane:name} : null,
    }));
  }
  function loadWindow(): void {
    frame = 0;
    initializePanePositions();
    if (!current || print) return;
    fitRowHeadings();
    const first = panes[0], split = effectiveView()?.pane;
    splitters.paint(first && split?.state==='split' ? {
      editable:!!options.editable&&!customViewGuid,
      width:first.frame.offsetWidth*screenMetrics.scale,height:first.frame.offsetHeight*screenMetrics.scale,
      headingWidth:first.headingWidth*screenMetrics.scale,headingHeight:first.headingHeight*screenMetrics.scale,rtl:rtl(),
      vertical:(split.xSplit ?? 0)>0,horizontal:(split.ySplit ?? 0)>0,
    } : undefined);
    const plans = panes.map(pane => ({ pane, windows: windowsFor(pane) }));
    if (!plans.some(plan => plan.windows.length)) return;
    const sheet = current.sheet.id;
    const ranges = plans.map(({ windows }) => windows.map(({ rows, columns }) => ({
      rowStart: itemAt(rows, 0).index, columnStart: itemAt(columns, 0).index, rowCount: itemAt(rows,rows.length-1).index - itemAt(rows, 0).index + 1,
      columnCount: itemAt(columns,columns.length-1).index - itemAt(columns, 0).index + 1,
    })));
    const compareSheet = options.compareTo?.(sheet);
    const keepActive = !ranges.some(group => group.some(range => active.row >= range.rowStart && active.row < range.rowStart + range.rowCount
      && active.column >= range.columnStart && active.column < range.columnStart + range.columnCount));
    const reference = address(active);
    const retained = keepActive ? cells.get(reference) : undefined;
    const key = JSON.stringify([sheet,compareSheet,liveRowHeadingWidth,ranges,keepActive ? reference : '']);
    if (key === lastWindow) {
      // The visible cell window was reused, but windowsFor rebuilt the heading strips.
      const areas=selectionAreas();
      highlightHeadings(areas,selectedMerge(areas));
      for (const pane of panes) positionTables(pane);
      positionCellInput();return;
    }
    lastWindow = key;
    windowRequest?.abort();
    const controller = new AbortController();
    windowRequest = controller;
    const windows = Promise.all(ranges.map(group => Promise.all(group.map(range =>
      options.read({ view: 'grid', sheet, ...range, ...(compareSheet ? { compareSheet } : {}),
        includeTextNeighbors: true, includePageBreaks: showPageBreaks||pageLines||paperLayout }, controller.signal).then(readGridWindow)))));
    const activeRead = keepActive && !retained ? options.read({ view: 'grid', sheet, rowStart:active.row, columnStart:active.column,
      rowCount:1, columnCount:1 },controller.signal).then(readGridWindow) : undefined;
    void Promise.all([windows,activeRead]).then(([groups, extra]) => {
        if (controller.signal.aborted || options.signal.aborted) return;
        cells.clear();
        if (retained) cells.set(reference,retained);
        for (const row of extra?.rows ?? []) for (const cell of row.cells) cells.set(cell.ref,cell);
        differences.clear();
        const localCells = groups.map(projections => {
          const data = new Map<string, Cell>();
          for (const projection of projections) {
            for (const item of projection.differences ?? []) differences.set(item.cell,item.kind);
            for (const row of projection.rows) for (const cell of row.cells) data.set(cell.ref, cell);
            for (const cell of projection.mergeAnchors ?? []) data.set(cell.ref, cell);
            for (const cell of projection.textNeighbors ?? []) data.set(cell.ref, cell);
          }
          for (const [ref, cell] of data) cells.set(ref, cell);
          return data;
        });
        for (const [index, plan] of plans.entries()) paint(plan.pane, plan.windows, itemAt(localCells, index),
          itemAt(groups, index).map(projection => ({boundaries:projection.pageBreaks ?? [],
            pages:projection.printPages ?? []})));
        grid.dataset.documentRevision = String(options.revision);
        paintValidationCircles();
        updateFormula();
        refreshClipboard();
      }).catch((error: unknown) => {
        if (controller.signal.aborted || options.signal.aborted || isAbortError(error)) return;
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
      data=options.read({view:'camera',sheet:sheet.id,source,drawingId:id},options.signal).then(cameraPage);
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
  function objectModels(ids:string[]) {
    const drawings=new Map((current?.sheet.drawings??[]).map(d=>[d.id,d]));
    return ids.map(id=>drawings.get(id)).filter((item):item is Fields=>!!item);
  }
  const objectSelection=worksheetObjectSelection(grid,{
    signal:options.signal,nodes:drawingActivators,label,primary:()=>drawnSelection?.node,focus:focusGrid,clear:clearDrawingSelection,
    available:()=>!!(options.editable&&current&&!print&&!entry&&!writing&&!composing&&!cellDrag&&!rangeDrag&&!fillDrag),
    editable:()=>!!changeAxis&&(!current?.sheet.protection?.sheet||current.sheet.protection.objects===false),
    changed:ids=>{
      const first=objectModels(ids)[0];
      if(first)options.drawing(ids.length>1?{...first,selectionIds:ids}:first);
    },
    arrange:key=>{
      if(!current||!changeAxis)return;
      const commands=arrangeDrawings(axes,current.sheet.id,objectModels(objectSelection.ids()),key);
      if(commands.length)app.act(()=>changeAxis({kind:'document.batch',commands}));
    },
  });
  function clearDrawingSelection(): void {
    objectSelection.clear();
    pendingDrawingFocus=undefined;
    endChartRangeDrag?.();
    drawnSelection?.editor?.stop();
    drawnSelection?.node.classList.remove('office-active-object');
    const chart=drawnSelection?.chart;
    drawnSelection = undefined;
    chart?.clear();
    if (chartRanges) {
      chartRanges = undefined;
      paintChartRanges();
    }
    options.drawing();
  }
  function selectChartSources(drawing:Fields,selected?:number): void {
    const chart=object(drawing.chart);
    const sheet=current?.sheet;
    const series=isList(chart.plots) ? chart.plots.flatMap(plot=>{
      const part=object(plot);
      return isList(part.series) ? part.series.map(object) : [];
    }) : [];
    const chosen=series.find(item=>item.index===selected) ?? series[0];
    if (!sheet || !chosen || chart.pivotSource) return;
    const ranges:ChartRange[] = ([
      ['categoriesFormula',chosen.categoryFormula ?? chosen.xFormula],
      ['valuesFormula',chosen.valueFormula ?? chosen.yFormula],
    ] as const).flatMap(([field,formula])=>{
      const bounds=sheetRange(stringValue(formula).replace(/^=/u,''));
      return bounds && (!bounds.sheet || bounds.sheet.toLowerCase()===sheet.name.toLowerCase()) ? [{field,bounds}] : [];
    });
    chartRanges={sheet:sheet.id,drawingId:stringValue(drawing.id),series:numeric(chosen.index),name:stringValue(chosen.name),ranges};
    paintChartRanges();
  }
  function paintChartRanges(): void {
    for (const cell of grid.querySelectorAll<HTMLTableCellElement>('td[data-row][data-column]')) {
      markChartRanges(cell,{row:Number(cell.dataset.row),column:Number(cell.dataset.column)});
    }
  }
  function markChartRanges(node:HTMLTableCellElement,position:Address): void {
    node.querySelectorAll(':scope > .worksheet-chart-source').forEach(mark=>mark.remove());
    const owner=chartRanges;
    if (!owner || current?.sheet.id!==owner.sheet) return;
    for (const range of owner.ranges) {
      const preview=chartRangeDrag?.source===range;
      const bounds=preview && chartRangeDrag ? chartRangeDrag.preview : range.bounds;
      if (!selectionContains(bounds,position.row,position.column)) continue;
      const edges=rangeEdgeWidths(node,position.row,position.column,bounds);
      if (!edges.includes('2px')) continue;
      const layer=element('span','worksheet-chart-source');
      layer.dataset.chartSource=range.field==='categoriesFormula' ? 'categories' : 'values';
      layer.toggleAttribute('data-adjusting',preview);
      layer.style.borderWidth=edges;
      if (!preview && !pickRange && changeAxis && !current.sheet.protection?.sheet) {
        const name=range.field==='categoriesFormula' ? label('类别区域','Category range') : label('数值区域','Value range');
        for (const end of ['start','end'] as const) {
          if (address(position)!==address(bounds[end])) continue;
          const handle=button(name+' · '+owner.name+' · '+(end==='start' ? label('起点','Start') : label('终点','End')),
            ()=>{},undefined,'worksheet-chart-source-handle');
          handle.replaceChildren();
          handle.dataset.chartEndpoint=end;
          handle.addEventListener('pointerdown',event=>beginChartRange(event,node,owner,range,end));
          layer.append(handle);
        }
      }
      node.append(layer);
    }
  }
  function beginChartRange(event:PointerEvent,node:HTMLElement,owner:ChartRanges,source:ChartRange,end:'start'|'end'): void {
    const pane=paneAt(node);
    if (!pane || event.button!==0 || endChartRangeDrag || !changeAxis || entry || writing || composing) return;
    event.preventDefault();
    event.stopPropagation();
    const listeners=new AbortController(),gesture=createRangePointer(event,pane);
    const fixed=source.bounds[end==='start' ? 'end' : 'start'];
    const state = {source,preview:source.bounds};
    chartRangeDrag=state;
    const preview=(point?:Address)=>{
      if (!point || current?.sheet.id!==owner.sheet) return;
      state.preview=selectionBox(fixed,point);
      paintChartRanges();
    };
    const clear=()=>{
      endChartRangeDrag=undefined;
      chartRangeDrag=undefined;
      listeners.abort();
      stopRangePointer(gesture);
      paintChartRanges();
    };
    endChartRangeDrag=clear;
    const signal=AbortSignal.any([listeners.signal,options.signal]);
    window.addEventListener('pointermove',event=>moveRangePointer(event,gesture,preview),{signal});
    window.addEventListener('pointerup',event=>{
      if (event.pointerId!==gesture.pointer) return;
      releaseRangePointer(event,gesture,preview);
      const next=state.preview;
      clear();
      if (!gesture.moved || formatRange(next.start,next.end)===formatRange(source.bounds.start,source.bounds.end)) return;
      const absolute=(cell:Address)=>'$'+sheetColumn(cell.column)+'$'+cell.row;
      const body=absolute(next.start)+':'+absolute(next.end);
      const prefix=source.bounds.sheet ? "'"+source.bounds.sheet.replaceAll("'","''")+"'!" : '';
      app.act(()=>changeAxis({kind:'sheet.updateChartSeries',sheetId:owner.sheet,drawingId:owner.drawingId,
        seriesIndex:owner.series,[source.field]:prefix+body}));
    },{signal});
    const cancel=(event:PointerEvent)=>{ if (event.pointerId===gesture.pointer) clear() };
    window.addEventListener('pointercancel',cancel,{signal});
    grid.addEventListener('lostpointercapture',cancel,{signal});
    window.addEventListener('keydown',event=>{
      if (event.key!=='Escape' || isComposing(event)) return;
      event.preventDefault();
      event.stopImmediatePropagation();
      clear();
    },{signal,capture:true});
  }
  function noteGeometry(ref:string) {
    const source = sheetAddress(ref);
    if (!source || print || grid.hidden) return;
    const root = grid.getBoundingClientRect();
    const scale = root.width / Math.max(1,grid.offsetWidth);
    if (!scale) return;
    const matching = [...grid.querySelectorAll<HTMLElement>('td[data-cell="'+ref+'"] .worksheet-review-marker')];
    matching.sort((left,right)=>Number(right.matches(':hover'))-Number(left.matches(':hover'))
      || Number(paneAt(right)===activePane)-Number(paneAt(left)===activePane));
    const sign = rtl() ? -1 : 1;
    for (const marker of matching) {
      const pane = paneAt(marker),owner = marker.closest('td');
      if (!pane || !owner) continue;
      const viewport = pane.scroller.getBoundingClientRect(), pin = marker.getBoundingClientRect();
      const box = owner.getBoundingClientRect();
      const physicalScale = viewport.width / Math.max(1,pane.scroller.offsetWidth);
      const bounds = {left:(viewport.left-root.left+(sign>0 ? pane.headingWidth*physicalScale : 0))/scale+4,
        right:(viewport.right-root.left-(sign<0 ? pane.headingWidth*physicalScale : 0))/scale-4,
        top:(viewport.top-root.top+pane.headingHeight*physicalScale)/scale+4,bottom:(viewport.bottom-root.top)/scale-4};
      const cell = {x:(pin.left+pin.width/2-root.left)/scale,y:(pin.top+pin.height/2-root.top)/scale};
      if (cell.x<bounds.left-4 || cell.x>bounds.right+4 || cell.y<bounds.top-4 || cell.y>bounds.bottom+4) continue;
      return {bounds,cell,source,scale,sign,zoom:physicalScale/scale,x:((sign>0 ? box.left : box.right)-root.left)/scale,y:(box.top-root.top)/scale};
    }
    return undefined;
  }
  function locateNote(ref:string,note:SheetReviewHint) {
    const geometry = noteGeometry(ref);
    if (!geometry || entry && !note.visible) return;
    const {bounds,cell,source,scale,zoom,sign,x,y} = geometry;
    let box:SheetNoteBox = {x:cell.x+(sign>0 ? 12 : -200),y:cell.y+7,width:188,height:84};
    if (note.anchor?.from && note.anchor.to) {
      const position = (point:SheetNoteAnchor['from']) => {
        const column = point.column+1,row = point.row+1;
        return {x:x+sign*zoom*(axes.columns.offset(column)-axes.columns.offset(source.column)+axes.columns.size(column)*point.columnOffset/1024),
          y:y+zoom*(axes.rows.offset(row)-axes.rows.offset(source.row)+axes.rows.size(row)*point.rowOffset/256)};
      };
      const from = position(note.anchor.from),to = position(note.anchor.to);
      box = {x:Math.min(from.x,to.x),y:from.y,width:Math.abs(to.x-from.x),height:to.y-from.y};
    }
    const width = Math.min(bounds.right-bounds.left,Math.max(104,box.width));
    const height = Math.min(bounds.bottom-bounds.top,Math.max(48,box.height));
    if (width<55 || height<30) return;
    const placed = {x:Math.min(bounds.right-width,Math.max(bounds.left,box.x)),
      y:Math.min(bounds.bottom-height,Math.max(bounds.top,box.y)),width,height};
    return {box:placed,cell,bounds,scale};
  }
  function nativeDrawingAnchor(kind: unknown, box: DrawingBox): SourceCommand<'sheet.setDrawingAnchor'>['anchor'] {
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
    pane.drawings = [];
    const zones = new Map<string,HTMLElement>();
    const frozen = frozenPanes();
    for (const drawing of current?.sheet.drawings ?? []) {
      if (drawing.hidden===true || drawing.emptyGeometry===true) continue;
      const anchor = object(drawing.anchor);
      const {start,width,height,fixedRow,fixedColumn} = sheetDrawingBox(axes,anchor,frozen);
      const node = element('div', 'worksheet-drawing');
      const tree = object(drawing.tree), transform = object(tree.transform);
      const rotation = numeric(drawing.rotation ?? transform.rotation);
      node.dataset.drawingKind = stringValue(drawing.kind);
      node.dataset.drawingName = stringValue(drawing.name);
      node.dataset.drawingId = stringValue(drawing.id);
      node.dataset.anchorMode = stringValue(object(drawing.anchorSource).editAs);
      node.style.insetInlineStart = start.x + pane.headingWidth + 'px';
      node.style.top = start.y + pane.headingHeight + 'px';
      node.style.width = Math.max(18, width || 280) + 'px';
      node.style.height = Math.max(18, height || 170) + 'px';
      if (rotation) node.style.transform = 'rotate('+rotation+'deg)';
      const zoneKey = Number(fixedRow)+':'+Number(fixedColumn);
      let zone = zones.get(zoneKey);
      if (!zone) {
        zone = element('div','worksheet-drawing-zone');
        zone.toggleAttribute('data-fixed-row',fixedRow);
        zone.toggleAttribute('data-fixed-column',fixedColumn);
        zones.set(zoneKey,zone);
        drawingLayer.append(zone);
      }
      pane.drawings.push({node,...start,fixedRow,fixedColumn});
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
      const chartHits:ChartHitList|undefined = drawing.chart && options.editable ? [] : undefined;
      if (control.kind && control.kind!=='checkbox') {
        const kind=stringValue(control.kind);
        const title=stringValue(control.label)||stringValue(drawing.name);
        const holder=element('div','worksheet-native-control');
        holder.dataset.formType=kind;
        const sheetId=current?.sheet.id;
        const blocked=!!(control.disabled||kind==='radio'&&control.readOnly||current?.sheet.protection?.sheet||!options.editable||!sheetId||!options.axisCommand);
        const write=(value?:number)=>{
            if(!sheetId||typeof control.id!=='string')return;
          return options.axisCommand?.({kind:'sheet.setFormControlValue',sheetId,controlId:control.id,
            ...(kind==='radio'?{checked:true}:optionalField('value',value))});
        };
        const put=(value?:number)=>app.act(()=>write(value));
        if(kind==='list'||kind==='combo'){
          const choices=element('select');
          for(const value of isList(control.items)?control.items:[])choices.append(new Option(String(value)));
          choices.selectedIndex=Number(control.value)-1;
          if(kind==='list'){
            const rows=Number(control.page);
            choices.size=rows>0?Math.max(2,Math.min(rows,choices.options.length)):4;
            if(rows>0&&height>4)for(const option of choices.options){
              option.style.minHeight='max(1.2em,'+((height-4)/rows)+'px)';
            }
            const top=Number(control.scrollPosition);
            if(Number.isInteger(top)&&top>=0&&top<choices.options.length)choices.dataset.firstItem=String(top);
          }
          choices.disabled=blocked;choices.ariaLabel=title;
          choices.onchange=()=>{
            const value=choices.selectedIndex+1;
            choices.selectedIndex=Number(control.value)-1;
            put(value);
          };
          holder.append(choices);
        }else if(kind==='radio'||kind==='spin'||kind==='scroll'){
          const input=element('input');input.disabled=blocked;input.ariaLabel=title;
          if(kind==='radio'){
            input.type='radio';input.checked=!!control.checked;
            if(control.groupIssue)input.title=input.ariaDescription=stringValue(control.groupIssue);
            // Leave the last committed state visible if a group or its return
            // cell rejects the edit. The next revision paints the selection.
            input.onclick=event=>{
              event.preventDefault();
              if(!control.checked)put();
            };
          }else {
            const edits=options.formNumbers;
            const target=edits && !blocked && sheetId ? {input,sheet:sheetId,pane:pane.name,
              drawing:stringValue(drawing.id),control:stringValue(control.id),revision:options.revision,value:Number(control.value),write} : undefined;
            mountFormNumber(input,control,change=>{
              if(target)app.act(()=>edits?.apply(target,change));
            },height>width);
            if(target)edits?.register(target,()=>{
              attachDrawings(pane);
              positionTables(pane);
            });
          }
          holder.append(input);
          if(kind==='radio')holder.append(element('span','',title));
        }else if(kind==='button'){
          const controlButton=button(title,()=>node.focus());controlButton.disabled=blocked;
          controlButton.title=label('本地按钮，不执行宏','Local button. Macros disabled.');holder.append(controlButton);
        }else holder.append(element('span','',title));
        node.append(holder);
      } else if (control.kind === 'checkbox') {
        const title = stringValue(control.label) || stringValue(drawing.name);
        const sheetId = current?.sheet.id;
        const box = element('label','worksheet-form-checkbox');
        const input = element('input');
        input.type = 'checkbox';
        input.checked = control.checked === true;
        input.indeterminate = control.mixed === true;
        const unavailable = current?.sheet.protection?.sheet ? label('工作表保护已锁定复选框','Worksheet protection locks this checkbox')
          : control.disabled === true ? label('复选框已停用','The checkbox is disabled')
          : !options.editable || !sheetId || !options.axisCommand ? label('只读工作表','Read-only worksheet') : undefined;
        input.disabled = Boolean(unavailable);
        input.setAttribute('aria-label',title);
        if (unavailable) {
          input.setAttribute('aria-description',unavailable);
          box.title = unavailable;
        }
        input.addEventListener('click',event => event.stopPropagation());
        input.addEventListener('change', () => {
          const checked = input.checked;
          input.checked = control.checked === true;
          input.indeterminate = control.mixed === true;
          const controlId=control.id;
          if(sheetId&&typeof controlId==='string')app.act(() => options.axisCommand?.({kind:'sheet.setFormCheckboxState',sheetId,controlId,checked}));
        });
        box.append(input,element('span','',title));
        node.append(box);
      } else if (drawing.chart) charts.push({ node, render: () => renderOfficeChart(object(drawing.chart),{},chartHits) });
      else if (drawing.slicer) {
        const source=object(drawing.slicer);
        const sheetId=current?.sheet.id;
        const select=sheetId && options.editable&&!current?.sheet.protection?.sheet&&source.selectable===true&&options.axisCommand
          ? (items:number[])=>app.act(()=>{
            const choices=isList(source.items)?source.items.map(object):[];
            const selected=choices.filter(item=>items.includes(numeric(item.index))).map(item=>stringValue(item.key));
            return options.axisCommand?.(source.tableId?{kind:'sheet.setAutoFilterColumn',sheetId,tableId:stringValue(source.tableId),
              reference:stringValue(source.reference),columnId:Number(source.columnId),criteria:selected.length===choices.length?null:
                {kind:'values',dateGroups:[],values:selected.filter(Boolean),blank:selected.includes('')}}:
              {kind:'sheet.filterPivotSlicer',sheetId,cachePart:stringValue(source.cachePart),name:stringValue(source.name),items});
          }) : undefined;
        const storage=sheetStorage()+':slicer-multiple:'+stringValue(drawing.id);
        node.append(paintSavedSlicer(source,label,select,select ? {
          multiple:localStorage.getItem(storage)==='true',set:multiple=>localStorage.setItem(storage,String(multiple)),
        } : undefined));
      }
      else if (drawing.timeline) {
        const source=object(drawing.timeline);
        const sheetId=current?.sheet.id;
        const select=sheetId && options.editable&&!current?.sheet.protection?.sheet&&source.selectable===true&&options.axisCommand
          ? (start:string,end:string)=>app.act(()=>options.axisCommand?.({kind:'sheet.filterPivotTimeline',sheetId,
            cachePart:stringValue(source.cachePart),name:stringValue(source.name),start,end})) : undefined;
        node.append(paintSheetTimeline(source,label,select));
      }
      else if (resource && drawing.kind==='attachment' && !options.editable && options.downloadAttachment) {
        const sheetId=current?.sheet.id;
        const file=stringValue(object(drawing.attachment).name);
        const control=button(label('下载附件 ','Download attachment ')+file,()=> {
          if(sheetId) app.act(()=>options.downloadAttachment?.(sheetId,stringValue(drawing.id)));
        },undefined,'worksheet-attachment-preview');
        control.replaceChildren(paintWorksheetPicture(drawing,options.picture(resource)));
        node.append(control);
      }
      else if (diagnostic.code) showUnavailable(stringValue(diagnostic.code));
      else if (resource) {
        const image = options.picture(resource);
        node.append(paintWorksheetPicture(drawing, image));
        if (drawing.kind === 'image') {
          if (image instanceof HTMLImageElement && !drawing.camera) installSheetPictureHitTest(node,image);
          image.addEventListener('error', () => showUnavailable('decode-error'), { once: true });
          void options.pictureUrl(resource).catch(() => showUnavailable('load-error'));
        }
      }
      else if (drawing.tree) node.append(paintWorksheetShape({...tree,transform:{...transform,rotation:0}},undefined,{width,height},id=>options.picture(id)));
      else continue;
      if (drawing.camera && current) paintCamera(node,drawing,Math.max(18,width || 280),Math.max(18,height || 170),current.sheet);
      if (current && options.editable&&!drawing.lockedCanvas) {
        const sheet = current.sheet;
        const isPivotControl=Boolean(drawing.slicer || drawing.timeline);
        node.toggleAttribute('data-pivot-control',isPivotControl);
        node.tabIndex = 0;
        node.setAttribute('aria-label', stringValue(drawing.name));
        let editor: ReturnType<typeof installSheetDrawingEditor> | undefined;
        const chart=chartHits && installSheetChartSelection(node,chartHits,()=>drawnSelection?.node===node,
          ()=>pane.scroller.getBoundingClientRect().width/Math.max(1,pane.scroller.offsetWidth) || 1,rotation,label,
          index=>{
            if (drawnSelection?.node!==node) return;
            selectChartSources(drawing,index);
            const plots=object(drawing.chart).plots;
            const source=records(plots).flatMap(plot=>records(plot.series)).find(item=>item.index===index);
            const point=Number(node.dataset.chartPoint);
            const native=isNumberList(source?.sourceIndices) ? source.sourceIndices[point] ?? point : point;
            if (Number.isInteger(native)) node.dataset.sourcePoint=String(native);
            else delete node.dataset.sourcePoint;
            options.drawing({...drawing,partKind:node.dataset.chartPart??'chart',axisKey:node.dataset.chartAxis,visiblePoint:point,seriesIndex:index,...(Number.isInteger(native)?{pointIndex:native}:{}),partName:[node.getAttribute('aria-description'),source?.name,
              isSheetList(source?.categories) ? source.categories[point] : undefined].filter(Boolean).join(' · ')});
          },options.signal);
        const select = () => {
          if (entry || writing || composing || cellDrag || fillDrag || rangeDrag) return false;
          if (drawnSelection?.node === node) return true;
          clearDrawingSelection();
          drawnSelection = omitUndefined({ node,editor,chart });
          node.classList.add('office-active-object');
          if (chart) selectChartSources(drawing,options.retainDrawing?.id===drawing.id ? options.retainDrawing?.seriesIndex : undefined);
          options.drawing(drawing);
          updateFormula();
          return true;
        };
        if(chart && !object(drawing.chart).pivotSource && object(drawing.chart).format==='classic'){
          const actions=element('div','sheet-chart-shortcuts');
          actions.addEventListener('pointerdown',e=>e.stopPropagation());
          actions.addEventListener('click',e=>e.stopPropagation());
          for(const [zh,en,glyph] of [['图表元素设置','Chart elements','plus'],['快速样式','Quick styles','paintbrush'],
            ['选择数据','Select data','filter']] as const){
            const name=label(zh,en);
            const item=button(name,()=>options.chartAction?.(name),glyph,'icon-button');
            item.title=name;
            actions.append(item);
          }
          node.append(actions);
          node.addEventListener('pointerdown',()=>{
            const bound=pane.scroller.getBoundingClientRect();
            actions.classList.toggle('flip',node.getBoundingClientRect().right>bound.right-48);
          },true);
        }
        drawingActivators.set(node,select);
        node.addEventListener('click',event=>{
          if (!(event.target instanceof Element)) return;
          if (!isPivotControl || !event.target.closest('.worksheet-slicer-items,.worksheet-timeline-controls,button,input,select')) select();
        });
        const copyChart = drawing.chart && options.copyChart && width>0 && height>0
          ? () => app.act(() => options.copyChart?.(sheet.id,stringValue(drawing.id),width,height)) : undefined;
        const editObjects=!sheet.protection?.sheet || sheet.protection.objects===false;
        const textEditable=drawing.kind==='shape'&&tree.storage==='sp'&&!!changeAxis&&editObjects&&!isPivotControl;
        const beginText=(letter?:string)=>{
          if(!textEditable||!changeAxis||node.querySelector('textarea')||!select())return;
          const draft=element('textarea','sheet-shape-edit');
          draft.setAttribute('aria-label',label('编辑对象文字','Edit shape text'));
          const original=isList(tree.paragraphs)&&tree.paragraphs.length?
            tree.paragraphs.map(p=>stringValue(object(p).text)).join('\n'):stringValue(tree.text);
          draft.maxLength=tree.wordArtPreset?160:4096;
          draft.value=letter===undefined?original:original+letter;
          let finished=false;
          const finish=(save:boolean,ribbon=false)=>{
            if(finished)return;
            finished=true;
            draft.remove();
            if(!ribbon&&drawnSelection?.node===node)options.drawing(drawing);
            if(save&&draft.value!==original)
              app.act(()=>changeAxis({kind:'sheet.setShapeText',sheetId:sheet.id,drawingId:stringValue(drawing.id),text:draft.value}));
          };
          draft.onselect=()=>{
            if(finished||draft.value!==original)return;
            const start=draft.selectionStart,end=draft.selectionEnd;
            if(drawnSelection?.node===node)options.drawing({...drawing,editingText:true,...(end>start?{textRange:{start,end}}:{})});
          };
          draft.onblur=e=>finish(true,e.relatedTarget instanceof Element&&!!e.relatedTarget.closest('.sheet-ribbon'));
          draft.onpointerdown=draft.onclick=event=>event.stopPropagation();
          draft.onkeydown=event=>{
            event.stopPropagation();
            if(event.isComposing)return;
            if(event.key==='Escape'||event.key==='Enter'&&(!event.shiftKey||tree.wordArtPreset)){
              event.preventDefault();
              finish(event.key!=='Escape');
              node.focus({preventScroll:true});
            }
          };
          node.append(draft);
          options.drawing({...drawing,editingText:true});
          draft.focus();
          draft.setSelectionRange(draft.value.length,draft.value.length);
        };
        if(textEditable)node.addEventListener('dblclick',event=>{event.stopPropagation();beginText()});
        node.addEventListener('keydown',event => {
          if (event.target!==node || event.defaultPrevented || isComposing(event)) return;
          if(textEditable&&drawnSelection?.node===node&&!event.metaKey&&!event.ctrlKey&&!event.altKey&&
             (event.key==='F2'||event.key==='Enter'||event.key.length===1)){
            event.preventDefault();event.stopPropagation();
            beginText(event.key.length===1?event.key:undefined);
            return;
          }
          if (event.key==='Enter') { event.preventDefault(); select(); return }
          if (drawnSelection?.node!==node) return;
          if ((event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey && event.key.toLowerCase()==='c' && copyChart) {
            event.preventDefault();
            event.stopPropagation();
            copyChart();
          } else if (event.key==='Escape') {
            event.preventDefault();
            if (chart?.escape()) return;
            clearDrawingSelection();
            focusGrid();
          } else if ((event.key==='Delete' || mac && event.key==='Backspace') && !event.ctrlKey && !event.metaKey && !event.altKey
              && changeAxis && editObjects && !isPivotControl) {
            event.preventDefault();
            if(drawing.control && (event.repeat || entry || writing || composing))return;
            const remove=drawing.control ? formControlDeletion(sheet.id,control,!editObjects)
              : {kind:'sheet.deleteDrawing' as const,sheetId:sheet.id,drawingId:stringValue(drawing.id)};
            if(remove)app.act(()=>changeAxis(remove));
          }
        });
        if (copyChart) node.addEventListener('contextmenu',event=>{
          event.preventDefault();
          event.stopPropagation();
          if (select()) app.popups.menu(cursor(event),[{label:label('复制图表','Copy chart'),icon:'copy',shortcut:mac?'⌘C':'Ctrl+C',run:copyChart}]);
        });
        const canPosition=!drawing.control || drawing.kind==='control' && !!control.kind && !control.disabled && !sheet.protection?.sheet;
        if (changeAxis && editObjects && canPosition && width > 0 && height > 0) {
          editor = installSheetDrawingEditor(app,node,drawing,{...start,width,height},{
            rtl:rtl(),limit:{width:axes.columns.total,height:axes.rows.total},signal:options.signal,
            overlay:grid,scale:()=>pane.scroller.getBoundingClientRect().width/Math.max(1,pane.scroller.offsetWidth) || 1,
            snap:box=>{
              const closest = (axis:Axis,distance:number) => {
                const at = axis.at(distance), before = axis.offset(at), after = axis.offset(at+1);
                return distance-before<after-distance ? before-distance : after-distance;
              };
              const fit = (axis:Axis,start:number,extent:number) => {
                const offsets = [closest(axis,start),closest(axis,start+extent)];
                const delta = Math.abs(itemAt(offsets, 0))<Math.abs(itemAt(offsets, 1)) ? itemAt(offsets, 0) : itemAt(offsets, 1);
                return Math.abs(delta)>8 ? start : Math.max(0,Math.min(axis.total-extent,start+delta));
              };
              return {...box,x:fit(axes.columns,box.x,box.width),y:fit(axes.rows,box.y,box.height)};
            },
            coordinates:box=>{
              const column = axes.columns.at(box.x),row = axes.rows.at(box.y);
              const x = Math.round(box.x-axes.columns.offset(column)),y = Math.round(box.y-axes.rows.offset(row));
              return address({row,column})+' · '+x+', '+y+label(' 像素',' px');
            },
            ...(['chart','group','image','shape'].includes(stringValue(drawing.kind)) ? {rotate:(rotation:number)=>changeAxis({
              kind:'sheet.setDrawingRotation',sheetId:sheet.id,drawingId:stringValue(drawing.id),rotation,
            })} : {}),
            select:() => {
              if (!select()) return false;
              node.focus({preventScroll:true});
              return true;
            },active:() => drawnSelection?.node === node,
            translate:(x,y)=>objectSelection.translate(x,y),
            commit:(next,crop) => {
              const objects=objectModels(objectSelection.ids());
              if(!crop&&objects.length>1&&width===next.width&&height===next.height){
                const move=anchorCommand(axes,sheet.id);
                const frames=objects.map(d=>({d,...sheetDrawingBox(axes,object(d.anchor))}));
                const dx=Math.max(-Math.min(...frames.map(f=>f.start.x)),Math.min(next.x-start.x,axes.columns.total-Math.max(...frames.map(f=>f.start.x+f.width))));
                const dy=Math.max(-Math.min(...frames.map(f=>f.start.y)),Math.min(next.y-start.y,axes.rows.total-Math.max(...frames.map(f=>f.start.y+f.height))));
                return changeAxis({kind:'document.batch',commands:frames.map(f=>move(f.d,f.start.x+dx,f.start.y+dy,f.width,f.height))});
              }
              const change={sheetId:sheet.id,drawingId:stringValue(drawing.id),anchor:nativeDrawingAnchor(anchor.kind,next)};
                return changeAxis(crop?{kind:'sheet.setDrawingCrop',...change,crop}:{kind:'sheet.setDrawingAnchor',...change});
            },
          });
          if (drawing.kind === 'image' && resource && !diagnostic.code) node.addEventListener('contextmenu',event => {
            event.preventDefault();
            if (!select()) return;
            app.popups.menu(cursor(event),[{
              label:label('裁剪图片','Crop picture'),icon:'crop',run:() => editor?.startCrop(),
            }]);
          });
        }
      }
      zone.append(node);
    }
    if (charts.length) pane.cancelChartPreview = mountSheetChartViewport(pane.scroller, charts);
    else delete pane.cancelChartPreview;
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
    splitters.cancel();
    splitters.paint();
    refreshBackground();
    const review = object(current?.sheet.review);
    const notes = isList(review.classicComments) ? review.classicComments.map(value=>{
      const note = object(value);
      return [stringValue(note.ref),{kind:'note',...optionalField('id', stringValue(note.id) || undefined),text:stringValue(note.text),
        readOnly:review.layoutReadOnly===true||note.readOnly===true,author:note.threadFallback ? label('批注留存文字（只读）','Saved comment text (read-only)') : stringValue(note.author),
        visible:note.visible===true,...optionalField('anchor', noteAnchor(note.anchor))}] as const;
    }) : [];
    const threads = isList(review.conversations) ? review.conversations.map(value=>{
      const thread = object(value);
      const first = isSheetList(thread.messages) ? object(thread.messages[0]) : {};
      const layout=object(thread.noteLayout);
      return [stringValue(thread.reference),{kind:'thread',text:stringValue(first.text),author:stringValue(object(first.author).displayName),
        visible:layout.visible===true,...optionalField('anchor', noteAnchor(layout.anchor))}] as const;
    }) : [];
    reviewMarks = new Map<string,SheetReviewHint>([...notes,...threads]);
    paintReviews();
    if (!current) return;
    worksheetFilterRange = sheetRange(current.sheet.autoFilter?.reference ?? '');
    pivotPresentation = indexSheetPivotPresentation(current.sheet.pivotPresentation);
    sparklines = new Map((current.sheet.sparklines ?? []).map(item => [stringValue(item.targetCell), item]));
    anchoredMerges = new Map((current.sheet.merges ?? []).map(merge => [
      address({ row: merge.startRow, column: merge.startColumn }), merge,
    ]));
    const isGrid = !current.sheet.kind || current.sheet.kind === 'worksheet';
    options.select(current.index);
    if (!isGrid || print) { latestSelection = undefined; summarize() }
    gridButton.setAttribute('aria-pressed', String(!print && !showPageBreaks && !paperLayout));
    printButton.setAttribute('aria-pressed', String(print));
    breaksButton.setAttribute('aria-pressed', String(!print && showPageBreaks));
    grid.toggleAttribute('data-page-preview',showPageBreaks);
    breaksButton.hidden = !isGrid;
    formula.hidden = !isGrid || print || !showBar;
    viewCopies.hidden = !isGrid;
    syncViewButtons();
    if (!isGrid || print) fillHandle.hidden = true;
    grid.hidden = !isGrid || print;
    entryStatus.hidden = !isGrid || print;
    if (!isGrid || print) cellErrorStatus.hidden = true;
    if (dateControl) dateControl.hidden = !isGrid || print;
    views.hidden = !isGrid;
    special.hidden = isGrid;
    special.replaceChildren();
    grid.dir = rtl() ? 'rtl' : 'ltr';
    grid.dataset.gridlines = String(effectiveView()?.showGridLines !== false);
    grid.dataset.headings = String(effectiveView()?.showRowColumnHeaders !== false);
    printTools.hidden = !isGrid || !print;
    actualSize.disabled = magnify.disabled = !isGrid || print;
    eye.disabled=highlight.main.disabled=highlight.arrow.disabled=!isGrid||print;
    printViewport.hidden = !isGrid || !print;
    tabButtons.forEach((tab, index) => {
      const selected = available[index]?.index === current?.index;
      tab.setAttribute('aria-selected', String(selected));
      tab.toggleAttribute('data-grouped', group.has(itemAt(available, index).sheet.id));
      tab.tabIndex = selected ? 0 : -1;
    });
    tabStrip.reveal(current.index);
    if (grid.hidden) tabStrip.updateViewport(0,0);
    paintTraceNavigation();
    showGroup();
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
    hoverDrawing(undefined);
    paneHost.replaceChildren();
    panes = [];
    activePane = undefined;
    initialPanePositions = undefined;
    if (isGrid) refreshGridZoom();
    filterStatus.hidden = true;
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
      const sheet = current.sheet;
      screenMetrics=worksheetScreen(sheet.layout,sheet.gridTypeface,mac);
      paneHost.style.zoom=String(screenMetrics.scale);
      paneHost.style.setProperty('--worksheet-grid-density',String(screenMetrics.scale));
      const layout = effectiveView();
      axes = viewAxes(layout?.pane?.state==='split'?1:singleScale);
      paintFilterStatus();
      const view = worksheetPanes(layout, axes, screenMetrics.scale);
      const groups = layout?.showRowColumnHeaders===false ? [] : sheet.outlineGroups ?? [];
      rowOutlineWidth = sheetOutlineDepth(groups,'row')*sheetOutlineLane;
      columnOutlineHeight = sheetOutlineDepth(groups,'column')*sheetOutlineLane;
      const headings=layout?.showRowColumnHeaders!==false;
      liveRowHeadingWidth = headings?worksheetRowHeading(screenMetrics.scale,1,view.panes.length===1?singleScale:1):0;
      const leftInset=liveRowHeadingWidth+rowOutlineWidth;
      const headingHeight=worksheetColumnHeading(screenMetrics.scale,view.panes.length===1?singleScale:1).height;
      const topInset=(headings?headingHeight:0)+columnOutlineHeight;
      grid.style.setProperty('--worksheet-row-heading-width',liveRowHeadingWidth+'px');
      grid.style.setProperty('--worksheet-outline-row-width',rowOutlineWidth+'px');
      grid.style.setProperty('--worksheet-outline-column-height',columnOutlineHeight+'px');
      paneHost.style.gridTemplateColumns = paneTracks(view.x,leftInset);
      paneHost.style.gridTemplateRows = paneTracks(view.y,topInset);
      const outline = (pane: GridPane, axis: 'row'|'column') => {
        const permission = axis==='row' ? 'formatRows' : 'formatColumns';
        const allowed = changeAxis && (!sheet.protection?.sheet || sheet.protection[permission]===false);
        const controls = mountSheetOutline(axis,groups,label,!pane.rowBand && !pane.columnBand,allowed ? (level,group)=>{
          if (entry || writing || composing) return;
          const action = group ? group.collapsed ? 'expand' : 'collapse' : 'showLevel';
          app.act(()=>changeAxis({
            kind:'sheet.setOutline',sheetId:sheet.id,axis,action,level,
            ...(group ? {first:group.first,last:group.last} : {}),
          }));
        } : undefined);
        pane.scaled.append(controls.root);
        return controls;
      };
      panes = view.panes.map(start => {
        const pane = createGridPane(app,start,leftInset,topInset);
        pane.columnHeads.style.blockSize=pane.corner.style.blockSize=headingHeight+'px';
        pane.frame.toggleAttribute('data-next-column',view.x>0 && !start.columnBand);
        pane.frame.toggleAttribute('data-next-row',view.y>0 && !start.rowBand);
        if (rowOutlineWidth && !pane.columnBand) pane.rowOutline = outline(pane,'row');
        if (columnOutlineHeight && !pane.rowBand) pane.columnOutline = outline(pane,'column');
        return pane;
      });
      const split = panes.length > 1;
      grid.style.zoom = split ? '' : String(singleScale);
      if (!split&&panes[0]) setupWorksheetZoomScrollbar(panes[0].scroller,screenMetrics.scale);
      options.drawing();
      for (const pane of panes) {
        pane.corner.addEventListener('click', () => {
          activePane = pane;
          selectEntireSheet(true);
        });
        pane.scroller.addEventListener('focus', () => {
          if (pane === activePane) updateFormula();
          else activatePane(pane);
          if (!entry && !writing && writable()) focusGrid();
        });
        pane.scroller.addEventListener('blur', () => { spokenSelection.textContent = '' });
        pane.scroller.addEventListener('wheel',event=>{
          if (event.ctrlKey && !event.shiftKey && event.deltaY && event.cancelable) {
            const control = (pane.zoomTools ?? gridZoom)?.querySelector<HTMLInputElement>('input[data-zoom]');
            if (!control) return;
            event.preventDefault();
            const currentZoom = parseFloat(control.value);
            const delta = event.deltaMode===1 ? 16*event.deltaY : event.deltaY;
            control.value = String(currentZoom*Math.exp(-delta/220));
            control.dispatchEvent(new Event('change'));
            return;
          }
          if (!event.cancelable || event.ctrlKey || event.metaKey) return;
          const horizontal = event.shiftKey && !event.deltaX && event.deltaY!==0;
          const dx = (horizontal ? event.deltaY : event.deltaX*(rtl()?-1:1))
            *(event.deltaMode===1 ? 16 : event.deltaMode===2 ? pane.scroller.clientWidth : 1);
          const dy = (horizontal ? 0 : event.deltaY)*(event.deltaMode===1 ? 16 : event.deltaMode===2 ? pane.scroller.clientHeight : 1);
          const x = scrollX(pane), y = scrollY(pane);
          const compressed = (axis:'column'|'row',position:number,delta:number) => {
            if (!delta || Math.max(position,position+delta)<=directScrollLimit) return false;
            const {physical,logical} = scrollLimits(pane,axis);
            return physical!==logical;
          };
          if (!horizontal && !compressed('column',x,dx) && !compressed('row',y,dy)) return;
          event.preventDefault();
          movePane(pane,x+dx,y+dy);
          schedule();
        },{passive:false,signal:options.signal});
        pane.frame.addEventListener('pointerdown',event => {
          if (!(event.target instanceof Element)) return;
          if (!event.target.closest('.worksheet-outline')) activatePane(pane);
        },{capture:true});
        if (split) {
          let mounted = false;
          const tools = mountZoomControls(app, zoomHost, sheetStorage() + ':zoom:' + pane.name, scale => {
            const anchor = mounted ? {x:scrollX(pane),y:scrollY(pane)} : undefined;
            pane.scaled.style.setProperty('--worksheet-pane-zoom',String(scale));
            pane.scaled.style.setProperty('--sheet-axis-zoom',String(scale));
            if (anchor) movePane(pane,anchor.x,anchor.y);
            schedule();
          },100,true,worksheetZoomBounds);
          mounted = true;
          if(options.editable)orderSheetZoom(tools);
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
  let dismissOutlineNotice:(()=>void)|undefined;
  function changeSheet(index: number): void {
    if (current?.index === index || writing || composing) return;
    dismissOutlineNotice?.();
    if (cellDrag) finishCellDrag(false);
    clearFillDrag();
    clearRangeDrag();
    clearTableResize();
    if (current && !print) rememberGrid();
    if (entry?.input === cellInput) transferEntryInput(formulaBar);
    point = formulaDrag = undefined;
    current = available.find(item => item.index === index);
    if (!entry && group.size && current && !group.has(current.sheet.id)) changeGroup(new Set<string>());
    refresh();
  }
  function locate(sheetId: string, reference: string, last = reference, firstActive = false): boolean {
    const node = available.find(item => item.sheet.id === sheetId);
    const start = sheetAddress(reference);
    const end = sheetAddress(last);
    if (!node || !start || !end) return false;
    changeSheet(node.index);
    setPrint(false);
    if (!selectable(start) || !selectable(end)) return false;
    choose(start, true);
    if (firstActive) selectBounds(start,end);
    else if (reference !== last) {
      active = anchorOf(end);
      choose(end, false, true);
    }
    schedule();
    return true;
  }
  function followSheetLocation(location: string, fromNameBox = false): boolean {
    const parse = (source: string) => sheetRange(fromNameBox && useR1C1 ? readR1C1Address(source,active) : source);
    const target = parse(location);
    const sheet = target?.sheet === undefined ? current?.sheet
      : available.find(({sheet}) => sheet.name.toLowerCase() === target.sheet?.toLowerCase())?.sheet;
    if (sheet && target) {
      // A reference entered in the name box selects the full rectangle but
      // leaves the input and formula bar anchored at its first cell.
      const first=fromNameBox&&location.includes(':');
      if(!locate(sheet.id,address(target.start),address(target.end),first))return false;
      if(first){
        navigatedWithin=active;
        rememberGrid();
      }
      return true;
    }
    if (fromNameBox && location.includes(',')) {
      const parts: string[] = [];
      let first = 0, quoted = false;
      for (let index=0;index<location.length;index++) {
        const character = location[index];
        if (character==="'") quoted = !quoted;
        if (character===',' && !quoted) {
          parts.push(location.slice(first,index).trim());
          first = index+1;
        }
      }
      parts.push(location.slice(first).trim());
      if (!quoted && parts.length>1 && parts.length<=64) {
        const parsed = parts.map(parse);
        const common = parsed.find(range=>range?.sheet)?.sheet;
        const targetSheet = common === undefined ? current?.sheet
          : available.find(({sheet})=>sheet.name.toLowerCase()===common.toLowerCase())?.sheet;
        if (targetSheet && parsed.every(range=>range!==undefined) && parsed.every(range=>range && (range.sheet===undefined || range.sheet.toLowerCase()===targetSheet.name.toLowerCase()))) {
          const ranges = combineSheetSelections(parsed);
          const [primary,...additional] = ranges;
          if (primary && ranges.length<=64) {
            restoreSelection({sheet:targetSheet.id,active:primary.start,origin:primary.start,extent:primary.end,additional});
            schedule();
            return true;
          }
        }
      }
    }
    const delimiter = location.lastIndexOf('!');
    const qualifier = delimiter<0 ? undefined : sheetRange(location.slice(0,delimiter+1)+'A1')?.sheet;
    const scope = delimiter<0 ? current?.sheet.id
      : qualifier && available.find(({sheet})=>sheet.name.toLowerCase()===qualifier.toLowerCase())?.sheet.id;
    const matches = namedRanges.filter(range=>range.name.toLowerCase()===location.slice(delimiter+1).toLowerCase());
    const named = matches.find(range=>range.scope===scope && scope!==undefined)
      ?? (delimiter<0 ? matches.find(range=>!range.scope) : undefined);
    return !!(named?.sheet && named.start && locate(named.sheet,named.start,named.end,true));
  }
  if(options.editable)document.addEventListener('keydown',event=>{
    if(event.key!=='Escape'||!print||event.defaultPrevented||!wrapper.isConnected||!wrapper.getClientRects().length||
        document.querySelector('dialog[open],.overlay-layer .menu')||document.activeElement?.closest('.worksheet-companion'))return;
    event.preventDefault();
    setPrint(false);
    activePane?.scroller.focus({preventScroll:true});
  },{signal:options.signal});
  function setPrint(value: boolean): void {
    if (value === print) return;
    if (cellDrag) finishCellDrag(false);
    clearFillDrag();
    clearRangeDrag();
    clearTableResize();
    if (value) {
      rememberGrid();
      printReference = address(active);
    }
    print = value;
    localStorage.setItem(options.storage + ':view', print ? 'print' : 'grid');
    refresh();
  }
  function changePageBreakView(value:boolean,layout=false):void {
    showPageBreaks=value;
    paperLayout=layout;
    localStorage.setItem(pageBreakKey,String(value));
    if(print){setPrint(false);return}
    breaksButton.setAttribute('aria-pressed',String(value));
    gridButton.setAttribute('aria-pressed',String(!value&&!paperLayout));
    syncViewButtons();
    grid.toggleAttribute('data-page-preview',value);
    for(const pane of panes) {
      pane.pageBoundaries?.root.remove();
      delete pane.pageBoundaries;
      for(const shade of pane.surface.querySelectorAll('.worksheet-print-shade'))shade.remove();
    }
    lastWindow = '';
    schedule();
  }
  grid.addEventListener('scroll', event => {
    const pane = panes.find(item => item.scroller === event.target);
    if (!pane || print || initialPanePositions || !pane.scroller.clientWidth || !pane.scroller.clientHeight) return;
    movePane(pane,scrollX(pane),scrollY(pane));
    rememberGrid();
    schedule();
  }, { capture: true, passive: true, signal: options.signal });
  function activatePane(pane: GridPane): void {
    if (pane === activePane) return;
    activePane = pane;
    tabStrip.updateViewport(pane.scroller.scrollWidth-pane.scroller.clientWidth,physicalScrollX(pane));
    updateFormula();
    rememberGrid();
  }
  const cellPosition = (cell: HTMLElement): Address => ({ row:Number(cell.dataset.row),column:Number(cell.dataset.column) });
  function cellAtPoint({clientX,clientY}: {clientX:number;clientY:number},
    cell = document.elementFromPoint(clientX,clientY)?.closest<HTMLTableCellElement>('td[data-cell]')) {
    if (!cell || !grid.contains(cell)) return;
    const box = cell.getBoundingClientRect();
    // Chromium can assign a subpixel table boundary to the next cell when the grid is zoomed.
    const dx = clientX<box.left ? -1 : clientX>=box.right ? 1 : 0;
    const dy = clientY<box.top ? -1 : clientY>=box.bottom ? 1 : 0;
    if (!dx && !dy) return cell;
    const neighbor = document.elementFromPoint(clientX+dx,clientY+dy)?.closest<HTMLTableCellElement>('td[data-cell]');
    if (!neighbor || neighbor===cell || paneAt(neighbor)!==paneAt(cell)) return cell;
    const bounds = neighbor.getBoundingClientRect();
    return clientX>=bounds.left && clientX<bounds.right && clientY>=bounds.top && clientY<bounds.bottom ? neighbor : cell;
  }
  function beginCellDrag(event: PointerEvent, pane: GridPane, previous?: SheetViewAnchor, toggle?: Address): void {
    cellDrag = { pointerId: event.pointerId, pane, startX: event.clientX, startY: event.clientY,
      x: event.clientX, y: event.clientY, captured: false, ...optionalField('previous', previous), ...optionalField('toggle', toggle),
      ...optionalField('edges', panes.length > 1 && !formulaDrag ? {row:splitEdge(),column:splitEdge()} : undefined) };
  }
  function referenceOperands({start,end}: FormulaMark,draft: CellDraft): ReferenceOperands | undefined {
    const text = draft.input.value.slice(start,end);
    const a1 = useR1C1 ? readR1C1Formula('='+text,draft.selection.active).slice(1) : text;
    const match = /^(.*!)?(\$?[A-Z]{1,3}\$?[1-9]\d*)(?::(\$?[A-Z]{1,3}\$?[1-9]\d*))?$/iu.exec(a1);
    if (match?.[2]) return { qualifier:match[1] ?? '',first:match[2],last:match[3] ?? match[2] };
    return undefined;
  }
  function beginReferenceAdjustment(event: PointerEvent, pane: GridPane, target: Address): boolean {
    if (!(event.target instanceof Element)) return false;
    const hit = event.target.closest<HTMLElement>('.worksheet-reference-hit');
    if (!hit || !entry || !current || !activeReference || !activeReferenceOperands) return false;
    const {start,end,area} = activeReference;
    const source = entry.input.value;
    const row = hit.dataset.vertical, column = hit.dataset.horizontal;
    const grip: ReferenceHandle = { ...optionalField('row', row==='start' || row==='end' ? row : undefined),
      ...optionalField('column', column==='start' || column==='end' ? column : undefined) };
    formulaDrag = { source,span:{start,end},...optionalField('previous', point),point:{sheetId:current.sheet.id,anchor:area.start,end:area.end,adjusting:true},
      adjustment:{...activeReferenceOperands,bounds:area,grabbed:target,...optionalField('grip', grip.row || grip.column ? grip : undefined)} };
    event.preventDefault();
    beginCellDrag(event,pane);
    return true;
  }
  function adjustFormulaPoint(gesture: FormulaDrag, target: Address): void {
    const next = anchorOf(target);
    const adjustment = gesture.adjustment;
    let anchor = gesture.point.anchor, end = next;
    if (adjustment) {
      const { bounds:{start,end:finish},grabbed,grip } = adjustment;
      if (grip) {
        anchor = { row:grip.row==='start' ? next.row : start.row,column:grip.column==='start' ? next.column : start.column };
        end = { row:grip.row==='end' ? next.row : finish.row,column:grip.column==='end' ? next.column : finish.column };
      } else {
        const rows = Math.min(sheetLimits.rows-finish.row,Math.max(1-start.row,next.row-grabbed.row));
        const columns = Math.min(sheetLimits.columns-finish.column,Math.max(1-start.column,next.column-grabbed.column));
        anchor = {row:start.row+rows,column:start.column+columns};
        end = {row:finish.row+rows,column:finish.column+columns};
      }
    }
    if (address(anchor)===address(gesture.point.anchor) && address(end)===address(gesture.point.end)) return;
    gesture.point.anchor = anchor;
    gesture.point.end = end;
    pointFormula(gesture);
  }
  function applyDraggedCell(target: Address): void {
    if (formulaDrag) {
      adjustFormulaPoint(formulaDrag,target);
    } else if (address(target) !== address(extent) && selectable(target)) {
      if (supplemental.length && combineSheetSelections([...supplemental, selectionBox(origin,target)]).length > 64) return;
      extent = target;
      updateFormula();
      rememberGrid();
    }
  }
  function edgeScrollRate(point: number, size: number, fixed: number): number {
    const edge = 24;
    if (point >= size - edge) return Math.min(1000, (point - size + edge) / edge * 480);
    if (point >= fixed && point < fixed + edge) return (point - fixed - edge) / edge * 480;
    if (!fixed && point < 0) return Math.max(-1000, (point - edge) / edge * 480);
    return 0;
  }
  function dragViewportCell(gesture: EdgePointer, dt: number): { target?:Address; scrolling:boolean } {
    const hit = cellAtPoint({ clientX: gesture.x, clientY: gesture.y });
    if (hit) gesture.pane = paneAt(hit) ?? gesture.pane;
    const { pane } = gesture;
    const rect = pane.scroller.getBoundingClientRect();
    const scale = rect.width / Math.max(1, pane.scroller.offsetWidth);
    if (!scale) return {scrolling:false};
    const frozen = frozenPanes();
    const pinnedX = axes.columns.offset(frozen.column + 1);
    const pinnedY = axes.rows.offset(frozen.row + 1);
    const x = (rtl() ? rect.right - gesture.x : gesture.x - rect.left) / scale - pane.headingWidth;
    const y = (gesture.y - rect.top) / scale - pane.headingHeight;
    const width = pane.scroller.clientWidth - pane.headingWidth;
    const height = pane.scroller.clientHeight - pane.headingHeight;
    const priorX = scrollX(pane), priorY = scrollY(pane);
    movePane(pane, priorX + edgeScrollRate(x, width, pinnedX) * dt, priorY + edgeScrollRate(y, height, pinnedY) * dt);
    const scrollLeft = scrollX(pane), scrollTop = scrollY(pane);
    const scrolling=scrollLeft!==priorX || scrollTop!==priorY;
    if (!scrolling && hit) return {target:cellPosition(hit),scrolling:false};
    const logicalX = Math.max(0, Math.min(x, width - .01));
    const logicalY = Math.max(0, Math.min(y, height - .01));
    const target = {
      column: axes.columns.at(logicalX + (logicalX >= pinnedX ? scrollLeft : 0)),
      row: axes.rows.at(logicalY + (logicalY >= pinnedY ? scrollTop : 0)),
    };
    if (scrolling) schedule();
    return {target,scrolling};
  }
  function splitDragTarget(gesture: CellDrag, time: number) {
    const {pane, edges} = gesture;
    if (!edges) return;
    const box = pane.scroller.getBoundingClientRect();
    const scale = box.width / Math.max(1,pane.scroller.offsetWidth);
    if (!scale) return;
    const x = (rtl() ? box.right - gesture.x : gesture.x - box.left) / scale - pane.headingWidth;
    const y = (gesture.y - box.top) / scale - pane.headingHeight;
    const width = pane.scroller.clientWidth - pane.headingWidth;
    const height = pane.scroller.clientHeight - pane.headingHeight;
    const dx = x < 0 && pane.columnBand ? -1 : x >= width && panes.some(p=>p.columnBand > pane.columnBand) ? 1 : 0;
    const dy = y < 0 && pane.rowBand ? -1 : y >= height && panes.some(p=>p.rowBand > pane.rowBand) ? 1 : 0;
    const left = scrollX(pane), top = scrollY(pane);
    const stepX = stepSplitEdge(edges.column,dx,time,true,left);
    const stepY = stepSplitEdge(edges.row,dy,time,false,top);
    if (!dx && !dy) return;
    gesture.crossed = true;
    const step = (axis:Axis,offset:number,direction:number,max:number,count:number) => {
      let index = axis.at(offset+.5);
      for (let i=0;i<count;i++) index=nextVisible(axis,index,direction,max);
      return axis.offset(index);
    };
    if (stepX !== undefined || stepY !== undefined) {
      movePane(pane,stepX ? step(axes.columns,stepX.offset,dx,sheetLimits.columns,stepX.count) : left,
        stepY ? step(axes.rows,stepY.offset,dy,sheetLimits.rows,stepY.count) : top);
      schedule();
    }
    const pick = (axis:Axis,offset:number,point:number,size:number) =>
      axis.at(offset + Math.max(.5,Math.min(point,size-.5)));
    return { column:pick(axes.columns,scrollX(pane),x,width), row:pick(axes.rows,scrollY(pane),y,height) };
  }
  function advanceCellDrag(time: number): void {
    dragFrame = 0;
    const gesture = cellDrag;
    if (!gesture?.captured) return;
    const splitTarget = splitDragTarget(gesture,time);
    if (splitTarget) {
      applyDraggedCell(splitTarget);
      dragFrame = requestAnimationFrame(advanceCellDrag);
      return;
    }
    const {target,scrolling} = dragViewportCell(gesture,dragTime ? Math.min(40,time-dragTime)/1000 : .016);
    if (target) applyDraggedCell(target);
    if (scrolling) {
      dragTime = time;
      dragFrame = requestAnimationFrame(advanceCellDrag);
    } else dragTime = 0;
  }
  function createRangePointer(event: PointerEvent,pane: GridPane): RangePointer {
    return {pointer:event.pointerId,pane,startX:event.clientX,startY:event.clientY,x:event.clientX,y:event.clientY,moved:false,frame:0,time:0};
  }
  function moveRangePointer(event: PointerEvent,gesture: RangePointer,paint: (target:Address | undefined)=>void): void {
    if (event.pointerId !== gesture.pointer || !(event.buttons & 1)) return;
    gesture.x = event.clientX;
    gesture.y = event.clientY;
    if (!gesture.moved) {
      if (Math.hypot(gesture.x-gesture.startX,gesture.y-gesture.startY)<4) return;
      grid.setPointerCapture(gesture.pointer);
      gesture.moved = true;
    }
    if (gesture.frame) return;
    function advance(time: number) {
      gesture.frame = 0;
      const {target,scrolling} = dragViewportCell(gesture,gesture.time ? Math.min(40,time-gesture.time)/1000 : .016);
      paint(target);
      gesture.time = scrolling ? time : 0;
      if (scrolling) gesture.frame = requestAnimationFrame(advance);
    }
    gesture.frame = requestAnimationFrame(advance);
  }
  function releaseRangePointer(event: PointerEvent,gesture: RangePointer,paint: (target:Address | undefined)=>void): void {
    if (!gesture.moved || gesture.time && gesture.x === event.clientX && gesture.y === event.clientY) return;
    gesture.x = event.clientX;
    gesture.y = event.clientY;
    paint(dragViewportCell(gesture,0).target);
  }
  function stopRangePointer(gesture: RangePointer): void {
    cancelAnimationFrame(gesture.frame);
    if (grid.hasPointerCapture(gesture.pointer)) grid.releasePointerCapture(gesture.pointer);
  }
  function moveCellDrag(event: PointerEvent): void {
    const gesture = cellDrag;
    if (!gesture || gesture.pointerId !== event.pointerId || !(event.buttons & 1)) return;
    gesture.x = event.clientX;
    gesture.y = event.clientY;
    if (!gesture.captured) {
      if (Math.hypot(gesture.x - gesture.startX, gesture.y - gesture.startY) < 4) return;
      grid.setPointerCapture(gesture.pointerId);
      gesture.captured = true;
    }
    if (gesture.edges) {
      // Start timing on entry, independent of the next animation frame.
      const target=splitDragTarget(gesture,event.timeStamp);
      if (target) applyDraggedCell(target);
    }
    if (!dragFrame) dragFrame = requestAnimationFrame(advanceCellDrag);
  }
  function finishCellDrag(accept: boolean): void {
    const gesture = cellDrag;
    if (!gesture) return;
    cellDrag = undefined;
    cancelAnimationFrame(dragFrame);
    dragFrame = dragTime = 0;
    if (grid.hasPointerCapture(gesture.pointerId)) grid.releasePointerCapture(gesture.pointerId);
    if (formulaDrag) {
      if (accept) formulaDrag = undefined;
      else cancelFormulaPoint();
      return;
    }
    if (!accept) {
      if (gesture.previous) restoreSelection(gesture.previous);
      return;
    }
    if (!gesture.captured && gesture.toggle && gesture.previous) {
      const previous = gesture.previous;
      const point = gesture.toggle;
      const merge = mergeAt(point);
      const removed = merge ? selectionBox({row:merge.startRow,column:merge.startColumn},{row:merge.endRow,column:merge.endColumn})
        : selectionBox(point,point);
      const areas = combineSheetSelections([...previous.additional,selectionBox(previous.origin,previous.extent)]);
      if (areas.some(area => selectionContains(area,point.row,point.column))) {
        const remaining = areas.flatMap(area => subtractSheetSelection(area,removed));
        if (!remaining.length || remaining.length > 64) { restoreSelection(previous); return }
        const prior = remaining.find(area => selectionContains(area,previous.active.row,previous.active.column));
        const main = prior ?? remaining.at(-1);
        if(!main)return;
        active = prior ? previous.active : main.start;
        origin = main.start;
        extent = main.end;
        supplemental = remaining.filter(area => area !== main);
        revealActiveCell();
        updateFormula();
        rememberGrid();
        return;
      }
    }
    if (gesture.crossed && !supplemental.length) {
      const bounds = mergedSelectionBounds();
      origin = bounds.start;
      extent = bounds.end;
      navigatedWithin = active;
      recordSplitSelection();
      updateFormula();
      rememberGrid();
    }
    if (!latestSelection) return;
    const selection=latestSelection;
    const painter=options.painter;
    if (painter?.active() && selection) app.act(() => painter.apply(selection));
    else if (gesture.captured && latestSelection.range.includes(':')) showQuickFormat();
  }
  function onSelectionBorder(cell: HTMLTableCellElement, event: MouseEvent): boolean {
    if (!cell.dataset.rangeEdges || selectedRanges.length !== 1 || options.painter?.active()) return false;
    const edges = cell.dataset.rangeEdges.split(' ');
    const box = cell.getBoundingClientRect();
    const guard = (edge: string, distance: number, length: number) => edges.includes(edge) && Math.abs(distance) <= Math.min(5,length/3);
    return guard('top',event.clientY-box.top,box.height) || guard('bottom',event.clientY-box.bottom,box.height)
      || guard(rtl() ? 'last' : 'first',event.clientX-box.left,box.width)
      || guard(rtl() ? 'first' : 'last',event.clientX-box.right,box.width);
  }
  function showQuickFormat(): void {
    const selection = latestSelection;
    // A range picker owns its hidden dialog. Opening a format toolbar here
    // would dismiss that dialog before returning the selected address.
    if (pickRange || wizardSheet || !options.quickFormat || !activePane || !selection || entry || supplemental.length || !selection.range.includes(':')) return;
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
    if (commit) {
      if(move.reorder&&move.insert!==event.shiftKey)move.time=0;
      move.insert = event.shiftKey;
      releaseRangePointer(event,move,updateRangeDestination);
    }
    clearRangeDrag();
    if (!commit || !current || !options.transfer || !move.destination || !move.end
      || address(move.destination) === address(move.source.start)) return;
    const order = move.insert?move.reorder:undefined;
    if (order && (order.issue || order.before===undefined)) return;
    const target: SheetRangeTransfer = { sheet:current.sheet.id,source:formatRange(move.source.start,move.source.end),
      destination:move.destination,end:move.end,copy:event.ctrlKey || event.metaKey,...optionalField('insert', insertionDirection(move)) };
    if (order?.before!==undefined) target.reorder = {axis:order.axis,before:order.before};
    app.act(() => options.transfer?.(target,cursor(event)));
  }
  function clearRangeDrag(): void {
    const move = rangeDrag;
    if (!move) return;
    rangeDrag = undefined;
    stopRangePointer(move);
    delete grid.dataset.rangeDragging;
    axisInsertion.hidden = true;
    paintFillArea();
    updateFormula();
  }
  function insertionDirection(gesture:NonNullable<typeof rangeDrag>): SheetRangeTransfer['insert'] {
    if (gesture.insert) return Math.abs(gesture.x-gesture.startX)>Math.abs(gesture.y-gesture.startY) ? 'right' : 'down';
    return undefined;
  }
  function paintRangeMove(gesture: NonNullable<typeof rangeDrag>): void {
    if (gesture.reorder&&gesture.insert) return;
    const insert = insertionDirection(gesture);
    grid.dataset.rangeDragging = insert ? 'insert-'+insert : gesture.copy ? 'copy' : 'move';
    const { destination, end, source } = gesture;
    paintFillArea(destination && end ? { from:destination, to:end } : undefined, insert ? undefined : (row,column,ref) => {
      if (!gesture.copy && row>=source.start.row && row<=source.end.row && column>=source.start.column && column<=source.end.column) return false;
      const cell = cells.get(ref);
      return Boolean(cell?.occupied || cell?.formula !== undefined || cell?.value !== undefined && cell.value !== '');
    },false,insert);
    if (!destination || !end) {
      entryStatus.textContent = label('请选择有效目标区域','Choose a valid destination range');
      return;
    }
    const target = formatRange(destination,end);
    if (insert) {
      entryStatus.textContent = label(gesture.copy?'插入副本到 ':'插入到 ',gesture.copy?'Insert a copy at ':'Insert at ')+target
        +(insert==='right' ? label(' · 后续单元格右移',' · Shift following cells right') : label(' · 后续单元格下移',' · Shift following cells down'));
      return;
    }
    const modifier = mac ? '⌘' : 'Ctrl';
    const action = gesture.copy ? label('复制到 ', 'Copy to ') + target
      : label('移动到 ', 'Move to ') + target + (app.language.startsWith('zh') ? ' · ' + modifier + ' 复制' : ' · ' + modifier + ' to copy');
    entryStatus.textContent = action + label(' · Shift 插入',' · Shift to insert');
  }
  function previewAxisMove(gesture:NonNullable<typeof rangeDrag>,hit:Address|undefined): void {
    const reorder = gesture.reorder;
    if (!reorder) return;
    const {axis} = reorder;
    const horizontal = axis==='column';
    const {source,pane} = gesture;
    grid.dataset.rangeDragging = 'reorder-'+axis;
    delete gesture.destination; delete gesture.end;
    delete reorder.before;
    delete reorder.issue;
    axisInsertion.hidden = true;
    const target = hit && pane.surface.querySelector('td[data-cell="'+address(hit)+'"]')?.getBoundingClientRect();
    if (!target || !hit || !current) {
      entryStatus.textContent = label('选择有效的行列插入位置','Choose a row or column insertion point');
      return;
    }
    const after = horizontal
      ? (rtl() ? gesture.x<target.left+target.width/2 : gesture.x>=target.left+target.width/2)
      : gesture.y>=target.top+target.height/2;
    const before = hit[axis]+Number(after);
    const first = source.start[axis], last = source.end[axis];
    const count = last-first+1;
    const affectedStart = Math.min(first,before), affectedEnd = Math.max(before,last+1)-1;
    const index = horizontal ? columnCaption : String;
    const span = first===last ? index(first) : index(first)+':'+index(last);
    if (before>=first && before<=last+1) {
      entryStatus.textContent = label('拖到所选行列之外','Drag beyond the selected rows or columns');
      return;
    }
    const ranges = [current.sheet.autoFilter?.reference,...(current.sheet.tables ?? []).map(table=>table.range)];
    const constrained = ranges.some(reference=>{
      const range = reference && sheetRange(reference);
      return range && range.start[axis]<=affectedEnd && range.end[axis]>=affectedStart;
    });
    const issue = group.size>1 ? label('成组工作表不能拖动重排','Ungroup worksheets to reorder rows or columns')
      : current.sheet.protection?.sheet ? label('工作表受保护','Worksheet is protected')
      : affectedStart<=frozenPanes()[axis] ? label('重排范围包含冻结行列','The move includes frozen rows or columns')
      : constrained ? label('重排范围包含筛选区域或表格','The move includes a filter range or table') : undefined;
    const newStart = before<first ? before : before-count;
    reorder.before = before;
    if (issue !== undefined) reorder.issue = issue; else delete reorder.issue;
    if (!issue) {
      gesture.destination = { ...source.start, [axis]:newStart };
      gesture.end = { ...source.end, [axis]:newStart+count-1 };
    }
    const viewport = pane.scroller.getBoundingClientRect();
    const root = grid.getBoundingClientRect();
    const scale = root.width / grid.offsetWidth || 1;
    const where = horizontal ? after===rtl() ? target.left : target.right : after ? target.bottom : target.top;
    axisInsertion.dataset.axis = axis;
    axisInsertion.toggleAttribute('data-blocked',Boolean(issue));
    Object.assign(axisInsertion.style,{
      left:(horizontal ? where-root.left : viewport.left-root.left)/scale+'px',
      top:(horizontal ? viewport.top-root.top : where-root.top)/scale+'px',
      width:(horizontal ? 3/scale : viewport.width/scale)+'px',height:(horizontal ? viewport.height/scale : 3/scale)+'px',
    });
    axisInsertion.hidden = false;
    entryStatus.textContent = issue ?? (horizontal ? label('移动列 ','Move columns ') : label('移动行 ','Move rows ')) + span
      + (after ? label(' · 放在 '+index(hit[axis])+' 之后',' · Place after '+index(hit[axis]))
        : label(' · 放在 '+index(hit[axis])+' 之前',' · Place before '+index(hit[axis])));
  }
  function updateRangeDestination(hit: Address | undefined): void {
    if (!rangeDrag) return;
    if (rangeDrag.reorder&&rangeDrag.insert) {
      paintFillArea();
      previewAxisMove(rangeDrag,hit);
      return;
    }
    axisInsertion.hidden=true;
    if (!hit) { delete rangeDrag.destination; delete rangeDrag.end; paintRangeMove(rangeDrag); return }
    const {source,grabbed} = rangeDrag;
    const row = rangeDrag.reorder?.axis==='column'?1:hit.row + source.start.row - grabbed.row;
    const column = rangeDrag.reorder?.axis==='row'?1:hit.column + source.start.column - grabbed.column;
    const end = { row:row+source.end.row-source.start.row, column:column+source.end.column-source.start.column };
    const valid = row > 0 && column > 0 && end.row <= sheetLimits.rows && end.column <= sheetLimits.columns;
    if (valid) { rangeDrag.destination = { row,column }; rangeDrag.end = end; }
    else { delete rangeDrag.destination; delete rangeDrag.end; }
    paintRangeMove(rangeDrag);
  }
  function hoverDrawing(next: HTMLElement | undefined): void {
    if (hoveredDrawing === next) return;
    hoveredDrawing?.removeAttribute('data-drawing-hover');
    next?.setAttribute('data-drawing-hover','');
    hoveredDrawing = next;
  }
  function refreshDrawingHover(event: PointerEvent): void {
    if (event.buttons || event.pointerType==='touch') return;
    const target = document.elementFromPoint(event.clientX,event.clientY)?.closest<HTMLElement>('.worksheet-drawing');
    hoverDrawing(target && grid.contains(target) ? target : undefined);
  }
  window.addEventListener('pointermove', event => {
    if (rangeDrag) {
      if (event.pointerId !== rangeDrag.pointer) return;
      rangeDrag.copy = event.ctrlKey || event.metaKey;
      rangeDrag.insert = event.shiftKey;
      moveRangePointer(event,rangeDrag,updateRangeDestination);
    } else {
      refreshDrawingHover(event);
      const cell = !event.buttons && !entry && options.transfer ? cellAtPoint(event) : undefined;
      grid.toggleAttribute('data-range-hover',Boolean(cell && onSelectionBorder(cell,event)));
    }
  },{signal:options.signal});
  grid.addEventListener('pointerleave',event=>{ if (!event.buttons) hoverDrawing(undefined) },{signal:options.signal});
  mountSheetTouch(grid,event=>{
    if (print || entry || writing || composing || touchSelectionDrag || endChartRangeDrag || cellDrag || fillDrag || rangeDrag) return;
    if (!(event.target instanceof Element)) return;
    const target=event.target;
    const controlScroll=target.closest<HTMLElement>('.worksheet-slicer-items');
    if (controlScroll) {
      const original=controlScroll.scrollTop;
      const item=target.closest<HTMLButtonElement>('.worksheet-slicer-item');
      return {pan:delta=>{controlScroll.scrollTop=original-delta.y},
        tap:()=>item?.click(), zoom(){},hold(){}};
    }
    if (target.closest('button,input,textarea,select,a,.worksheet-drawing')) return;
    const pane=paneAt(target),hit=cellAtPoint(event);
    if (!pane || !hit) return;
    const source=current?.sheet.id,position=cellPosition(hit),x=scrollX(pane),y=scrollY(pane);
    const scale=pane.scroller.getBoundingClientRect().width/Math.max(1,pane.scroller.offsetWidth) || 1;
    const zoom=(pane.zoomTools ?? gridZoom)?.querySelector<HTMLInputElement>('input[data-zoom]');
    const initialZoom=zoom ? parseFloat(zoom.value) : 100;
    const select=()=>{
      if (current?.sheet.id!==source) return;
      activePane=pane;
      choose(position);
      focusGrid();
    };
    return {
      pan(delta) {
        if (current?.sheet.id!==source) return;
        movePane(pane,x+(rtl()?1:-1)*delta.x/scale,y-delta.y/scale);
        schedule();
      },
      zoom(factor) {
        if (!zoom || current?.sheet.id!==source) return;
        zoom.value=String(initialZoom*factor);
        zoom.dispatchEvent(new Event('change'));
      },
      tap:select,
      hold() {
        if (current?.sheet.id!==source) return;
        if (!selectionAreas().some(range=>selectionContains(range,position.row,position.column))) select();
        const owner=latestSelection;
        if (owner) options.cellMenu?.(cursor(event),hit,owner);
      },
    };
  },touch=>{
    if (touchSelection===touch) return;
    touchSelection=touch;
    updateFormula();
  },options.signal);
  for (const event of ['keydown', 'keyup'] as const) grid.addEventListener(event, key => {
    if (!['Control','Meta','Shift'].includes(key.key)) return;
    if (rangeDrag && grid.dataset.rangeDragging) {
      rangeDrag.copy = key.ctrlKey || key.metaKey;
      rangeDrag.insert = key.shiftKey;
      paintRangeMove(rangeDrag);
    }
    if (fillDrag?.moved && fillDrag.target && !fillDrag.shrink) {
      fillDrag.repeat = key.ctrlKey || key.metaKey;
      showFillDirection(fillDrag,fillDrag.target,fillBounds(fillDrag,fillDrag.target));
    }
  }, { signal:options.signal });
  window.addEventListener('pointerup', event => { finishRangeDrag(event,true); refreshDrawingHover(event) },{signal:options.signal});
  grid.addEventListener('lostpointercapture', event => finishRangeDrag(event,false),{signal:options.signal});
  window.addEventListener('pointercancel', event => finishRangeDrag(event,false),{signal:options.signal});
  grid.addEventListener('contextmenu', event => {
    if (!(event.target instanceof Element)) return;
    const cell = cellAtPoint(event,event.target.closest<HTMLTableCellElement>('td[data-cell]'));
    const pane = paneAt(event.target);
    if (!options.cellMenu || !pane || !cell || event.target.closest('input,textarea,button,.worksheet-link,.worksheet-drawing')) return;
    event.preventDefault();
    closeQuickFormat?.();
    activatePane(pane);
    if (!selectable(cellPosition(cell))) return;
    if (cell.getAttribute('aria-selected') !== 'true') choose(cellPosition(cell));
    focusGrid();
    if (latestSelection) options.cellMenu(cursor(event),cell,latestSelection);
  });
  grid.addEventListener('pointerdown', event => {
    const pane = paneAt(event.target);
    if (!(event.target instanceof Element)) return;
    const cell = cellAtPoint(event,event.target.closest<HTMLTableCellElement>('td[data-cell]'));
    if (!pane || !cell || event.button !== 0
      || event.target.closest('input, textarea, button, .worksheet-review-marker, .worksheet-link')) return;
    if (writing || composing || cellDrag || rangeDrag || fillDrag) { event.preventDefault(); return }
    const target = anchorOf(cellPosition(cell));
    if (!entry && !selectable(target)) { event.preventDefault(); return }
    if (cameraPlacement) {
      event.preventDefault();
      const source=cameraPlacement;
      cancelCameraPlacement();
      if (!current || current.sheet.protection?.sheet || entry || print) return;
      const sheet=current.sheet.id;
      const qualifier=source.sheet===sheet ? '' : "'" + source.name.replaceAll("'","''") + "'!";
      app.act(()=>source.drop({sheet,...target},qualifier+source.range));
      return;
    }
    if (entry && current) {
      if (beginReferenceAdjustment(event,pane,target)) return;
      const control = entry.input;
      const source = control.value;
      const start = control.selectionStart ?? 0, end = control.selectionEnd ?? start;
      const marked = useR1C1 && !entry.textOnly ? r1c1FormulaReferences(source,entry.selection.active).find(
        reference=>start>=reference.start && end<=reference.end) : undefined;
      const span = entry.textOnly ? undefined : marked ?? xlsxFormulaPointSpan(source,start,end);
      event.preventDefault();
      if (span) {
        const next = { sheetId: current.sheet.id, anchor: target, end: target };
        formulaDrag = { source, span, point: next, ...optionalField('previous', point) };
        beginCellDrag(event, pane);
        pointFormula(formulaDrag);
        return;
      }
      submitEntry(true, { sheet: current.sheet.id, active: target, origin: target, extent: target, additional: [], pane: pane.name });
      return;
    }
    const border=options.transfer&&!entry&&onSelectionBorder(cell,event)?sheetRange(selectedRanges[0]??''):undefined;
    const source=border&&(!event.shiftKey||sheetRangeAxis(border))?border:undefined;
    if (source) {
      event.preventDefault();
      activePane = pane;
      pane.scroller.focus({preventScroll:true});
      const axis = sheetRangeAxis(source);
      rangeDrag = { ...createRangePointer(event,pane), source, grabbed:target, copy:event.ctrlKey || event.metaKey, insert:event.shiftKey,
        ...(axis ? {reorder:{axis}} : {}) };
      return;
    }
    event.preventDefault();
    const multiple = !event.shiftKey && (event.ctrlKey || event.metaKey);
    beginCellDrag(event, pane, selectionAnchor(), multiple ? target : undefined);
    activePane = pane;
    choose(target, false, event.shiftKey, multiple);
    if(event.shiftKey||multiple){
      navigatedWithin=active;
      updateFormula();
      rememberGrid();
    }
    focusGrid();
  });
  grid.addEventListener('click', event => {
    const pane = paneAt(event.target);
    if (!(event.target instanceof Element)) return;
    const cell = event.target.closest<HTMLTableCellElement>('td[data-cell]');
    if (pane && event.detail === 0 && cell && !(event.target instanceof HTMLInputElement)) {
      activePane = pane;
      choose({ row: Number(cell.dataset.row), column: Number(cell.dataset.column) }, false, event.shiftKey);
      focusGrid();
    }
  });
  grid.addEventListener('pointermove', event => {
    if (!(event.buttons & 1)) return;
    if (axisDrag?.pointer === event.pointerId) {
      if (!(event.target instanceof Element)) return;
      const head = event.target.closest<HTMLElement>('[data-axis][data-index]');
      const index = Number(head?.dataset.index);
      if (head?.dataset.axis === axisDrag.kind && index && index !== axisDrag.index) {
        axisDrag.index = index;
        selectGridAxis(axisDrag.kind,index,true);
      }
      return;
    }
  });
  const stopDragging = (event: PointerEvent) => {
    if (axisDrag?.pointer === event.pointerId) axisDrag = undefined;
    if (cellDrag?.pointerId !== event.pointerId) return;
    const accept = event.type === 'pointerup';
    if (accept && cellDrag.captured) {
      cellDrag.x=event.clientX;
      cellDrag.y=event.clientY;
      const target=splitDragTarget(cellDrag,event.timeStamp);
      const cell=target ? undefined : cellAtPoint(event);
      if (target) applyDraggedCell(target);
      else if (cell) applyDraggedCell(cellPosition(cell));
    }
    finishCellDrag(accept);
  };
  window.addEventListener('pointermove', moveCellDrag, { signal: options.signal });
  window.addEventListener('pointerup', stopDragging, { signal: options.signal });
  window.addEventListener('pointercancel', stopDragging, { signal: options.signal });
  grid.addEventListener('lostpointercapture', stopDragging, { signal: options.signal });
  grid.addEventListener('dblclick', event => {
    if (!(event.target instanceof Element)) return;
    const cell = cellAtPoint(event,event.target.closest<HTMLTableCellElement>('td[data-cell]'));
    if (!cell || event.target.closest('button, input, textarea') || entry) return;
    const caret = document.caretRangeFromPoint(event.clientX, event.clientY);
    const container = caret?.startContainer;
    const base = (container instanceof HTMLElement ? container : container?.parentElement)?.closest<HTMLElement>('.worksheet-cell-base');
    const source = currentEntry();
    let offset: number | undefined;
    if (caret && base && cell.contains(base) && source && scalar(cells.get(source.cell)?.value) === source.original) {
      const prefix = document.createRange();
      prefix.selectNodeContents(base);
      prefix.setEnd(caret.startContainer, caret.startOffset);
      offset = source.original.slice(0, Number(base.dataset.sourceStart) + prefix.toString().length).replace(/\r\n?/gu,'\n').length;
    }
    startEntry(cellInput, undefined, offset);
  });
  grid.addEventListener('keydown', event => {
    const pane = event.target === cellInput && !entry ? activePane : panes.find(item => item.scroller === event.target);
    if (!pane || writing || isComposing(event)) return;
    if (event.shiftKey && event.altKey && !event.metaKey && !event.ctrlKey && !entry && changeAxis
        && current && latestSelection?.sheet===current.sheet.id && (event.key==='ArrowRight' || event.key==='ArrowLeft')) {
      event.preventDefault();
      if (!event.repeat) sheetOutlineActions(app,latestSelection,current.sheet.outlineGroups??[],
        current.sheet.protection,changeAxis).edit(event.key==='ArrowRight'?'group':'ungroup');
      return;
    }
    if (event.key === 'Escape' && tableResize) {
      // A held resize gesture still commits at the release point.
      event.preventDefault();
      return;
    }
    if (event.key === 'Escape' && cellDrag) {
      event.preventDefault();
      finishCellDrag(false);
      return;
    }
    if (event.key === 'Escape' && fillDrag) {
      event.preventDefault();
      clearFillDrag();
      fillClick = undefined;
      return;
    }
    if (event.key === 'Escape' && rangeDrag) {
      event.preventDefault();
      clearRangeDrag();
      return;
    }
    if (event.key === 'Escape' && (fillChoice || pasteChoice || painterChoice)) {
      event.preventDefault();
      fillChoice = undefined;
      pasteChoice = undefined;
      painterChoice = undefined;
      updateFormula();
      return;
    }
    if (event.key === 'Escape' && options.painter?.active()) {
      options.painter.cancel();
      return;
    }
    if (event.key === 'Escape' && options.clearClipboardSource?.()) {
      event.preventDefault();
      return;
    }
    if ((event.key === 'Delete' || event.key === 'Backspace') && !event.ctrlKey && !event.metaKey && !event.altKey
        && latestSelection && options.clearCells) {
      event.preventDefault();
      const selection=latestSelection;
      app.act(() => options.clearCells?.(selection));
      return;
    }
    if ((event.key === 'Enter' || event.key === 'Tab' && options.editable) && !event.ctrlKey && !event.metaKey && !event.altKey) {
      event.preventDefault();
      navigateInput(event.key === 'Enter' ? 'row' : 'column',event.shiftKey ? -1 : 1);
      return;
    }
    if ((event.key === 'ContextMenu' || event.key === 'F10' && event.shiftKey) && latestSelection && options.cellMenu) {
      const cell = pane.surface.querySelector<HTMLElement>('.worksheet-active-cell');
      if (cell) { event.preventDefault(); options.cellMenu(cell,cell,latestSelection); return }
    }
    const shortcut = (event.metaKey || event.ctrlKey) && !event.altKey;
    if(shortcut && (event.code==='Digit9'||event.code==='Digit0') && changeAxis && options.editable && current){
      const row=event.code==='Digit9';
      const axis=row?'row':'column';
      const permissions=current.sheet.protection;
      if(permissions?.sheet && permissions[row?'formatRows':'formatColumns']!==false)return;
      event.preventDefault();
      event.stopPropagation();
      if(event.repeat||entry||writing||composing)return;
      const sheet=current.sheet.id;
      const spans=dimensionSpans(axis,active[axis],true);
      const sizes=row?axes.rows:axes.columns;
      const restore=event.shiftKey;
      app.act(async()=>{
        const edits=spans.flatMap(({min,max})=>{
          if(restore&&min===max&&sizes.size(min)!==0){
            while(min>1&&!sizes.size(min-1))min--;
          }
          const edit=sheetAxisVisibility(sheet,axis,min,max,!restore);
          return edit.kind==='document.batch'?edit.commands:[edit];
        });
        if(edits.length)await changeAxis(edits.length===1?itemAt(edits, 0):{kind:'document.batch',commands:edits});
      });
      return;
    }
    if (shortcut && event.shiftKey && event.key.toLowerCase() === 'l' && options.toggleFilter) {
      event.preventDefault();
      if (options.editable && !entry && !writing) options.toggleFilter();
      return;
    }
    if (shortcut && event.key.toLowerCase() === 'a' && !event.shiftKey) {
      event.preventDefault();
      selectDataRegion();
      return;
    }
    if (shortcut && event.key.toLowerCase() === 'c' && !event.shiftKey && visibleCopyRange()) {
      event.preventDefault();
      if (options.copyNative && selectedRanges.length===1) app.act(options.copyNative);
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
    if (event.altKey && event.shiftKey && event.key==='ArrowDown' && !pasteOptions.hidden) {
      event.preventDefault();
      pasteOptions.click();
      return;
    }
    if (event.altKey && event.key === 'ArrowDown' && !validationList.hidden) {
      event.preventDefault();
      openValidationChoices();
      return;
    }
    if (event.altKey) return;
    if(event.key===' '&&!shortcut&&!event.shiftKey&&!entry&&latestSelection?.cellControl&&
        latestSelection.range===latestSelection.cell&&selectedRanges.length===1){
      const box=pane.surface.querySelector<HTMLInputElement>('td.worksheet-active-cell input.worksheet-cell-checkbox');
      if(box){
        event.preventDefault();
        if(!event.repeat&&!box.disabled)box.click();
        return;
      }
    }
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
    if (event.key === 'F2' && writable()) { event.preventDefault(); startEntry(cellInput); return }
    const leading = rtl() ? 1 : -1;
    const step = { ArrowLeft: [0, leading], ArrowRight: [0, -leading], ArrowUp: [-1, 0], ArrowDown: [1, 0] }[event.key];
    const from = event.shiftKey ? extent : active;
    if (event.key === 'PageDown' || event.key === 'PageUp') {
      event.preventDefault();
      const direction = event.key === 'PageDown' ? 1 : -1;
      const fixed = axes.rows.offset(frozenPanes().row + 1);
      const page = Math.max(1, pane.scroller.clientHeight - pane.headingHeight - fixed);
      const top = scrollY(pane);
      const position = Math.max(fixed + top, axes.rows.offset(from.row));
      // Round the travelled distance toward the starting row on both page directions.
      // Otherwise partial rows lose an extra row on every down/up cycle.
      const y=Math.max(fixed, Math.min(axes.rows.total - 0.001, position + page * direction));
      const at=axes.rows.at(y);
      const row=direction<0&&axes.rows.offset(at)<y-.01&&at<from.row-1?nextVisible(axes.rows,at,1,sheetLimits.rows):at;
      if (row !== from.row) {
        movePane(pane, scrollX(pane), Math.max(0, top + page * direction));
        choose({ row, column: from.column }, true, event.shiftKey);
      }
    } else if (event.key === 'Home') {
      event.preventDefault();
      choose({ row: shortcut ? axes.rows.at(0) : from.row, column: axes.columns.at(0) }, true, event.shiftKey);
    } else if (event.key === 'End' && shortcut && current) {
      event.preventDefault();
      choose(current.sheet.usedCell ?? { row: current.sheet.maxRow, column: current.sheet.maxColumn }, true, event.shiftKey);
    } else if (step && shortcut) {
      event.preventDefault();
      requestNavigation({ view: 'selection-edge', cell: address(from), axis: step[0] ? 'row' : 'column',
        direction: step[0] || step[1] }, result => {
        const target = sheetAddress(stringValue(result.cell));
        if (target) choose(target, true, event.shiftKey);
      });
    } else if (step) {
      event.preventDefault();
      const merged = mergeAt(from);
      const row = (itemAt(step, 0) > 0 ? merged?.endRow : merged?.startRow) ?? from.row;
      const column = (itemAt(step, 1) > 0 ? merged?.endColumn : merged?.startColumn) ?? from.column;
      choose({ row: nextVisible(axes.rows, row, itemAt(step, 0), sheetLimits.rows),
        column: nextVisible(axes.columns, column, itemAt(step, 1), sheetLimits.columns) }, true, event.shiftKey);
    }
  });
  for(const control of [nameBox,formulaBar,cellInput]){
    control.addEventListener('focus',()=>{if(noteObjectName)reviewBubbles.deselect()});
  }
  nameBox.addEventListener('keydown', event => {
    if (!['Enter','Escape'].includes(event.key) || event.isComposing || composing || writing) return;
    event.preventDefault();
    if (entry) { entry.input.focus(); return }
    if (drawnSelection) clearDrawingSelection();
    const value = nameBox.value.trim();
    if(event.key==='Enter'&&!followSheetLocation(value,true)){
      const name=value.toLowerCase();
      const allowed=options.editable&&changeAxis&&current&&!options.finalized&&!customViewGuid&&
        !current.sheet.protection?.sheet&&selectionAreas().length===1&&[...value].length<=255&&
        /^[\p{L}_\\][\p{L}\p{N}_.\\]*$/u.test(value)&&
        !/^(?:[RC]|[A-Z]{1,3}\d+|R\d+C\d+|_xlnm\..*|_xlfn\..*)$/iu.test(value)&&
        !options.reservedNames?.some(item=>item.toLowerCase()===name)&&
        !options.definedNames.some(item=>item.name.toLowerCase()===name)&&!nameOccurrences.has(name);
      if(allowed&&current&&changeAxis){
        const absolute=({row,column}:Address)=>'$'+sheetColumn(column)+'$'+row;
        const {start,end}=selectionBox(origin,extent);
        const ref=absolute(start)+(address(start)===address(end)?'':':'+absolute(end));
        const formula="'"+current.sheet.name.replaceAll("'","''")+"'!"+ref;
        // The selection now has a name. Do not restore the previous
        // address-only display when the AST change remounts this sheet.
        navigatedWithin=undefined;
        rememberGrid();
        app.act(()=>changeAxis({kind:'workbook.upsertDefinedName',name:value,formula}));
      }else{
        const message=label('请输入正确的引用位置或有效的名称。','Enter a valid reference or name.');
        const box=element('div','menu sheet-table-message worksheet-name-error');
        box.setAttribute('role','alertdialog');
        box.setAttribute('aria-modal','true');
        box.setAttribute('aria-label',message);
        const warning=element('span','sheet-table-symbol','!');
        warning.dataset.kind='warning';
        warning.setAttribute('aria-hidden','true');
        const actions=element('div','sheet-table-actions');
        const accept=button(label('确定','OK'),()=>app.popups.close(true));
        accept.classList.add('primary-button');
        actions.append(accept);
        box.append(warning,element('span','',message),actions);
        focusGrid();
        updateFormula();
        app.popups.open(new DOMRect((innerWidth-340)/2,(innerHeight-146)/2,0,0),box,false,true,'bottom',focusGrid);
        accept.focus();
        return;
      }
    }
    focusGrid();
    updateFormula();
  });
  function pointFormula(gesture: FormulaDrag): void {
    if (!entry || !current) return;
    const { anchor, end } = gesture.point;
    const first = address({ row: Math.min(anchor.row, end.row), column: Math.min(anchor.column, end.column) });
    const last = address({ row: Math.max(anchor.row, end.row), column: Math.max(anchor.column, end.column) });
    const name=current.sheet.name;
    const qualifier = entry.sheetId === current.sheet.id ? '' :
      /^Sheet[1-9]\d*$/iu.test(name) ? name+'!' : "'"+name.replaceAll("'","''")+"'!";
    const adjustment = gesture.adjustment;
    const styled = (position: Address, operand: string) => (operand.startsWith('$')?'$':'')+sheetColumn(position.column)
      +(/\$\d/u.test(operand)?'$':'')+position.row;
    const reference = adjustment ? adjustment.qualifier+styled(anchor,adjustment.first)
        +(address(anchor)===address(end)?'':':'+styled(end,adjustment.last))
      : qualifier + first + (first === last ? '' : ':' + last);
    const pivot=!adjustment&&first===last?pivotReference(pivotOwner(anchor),anchor,qualifier):undefined;
    const value = showFormula('='+(pivot??reference),entry.selection.active).slice(1);
    const control = entry.input;
    delete entry.formulaIssue;
    control.value = gesture.source.slice(0, gesture.span.start) + value + gesture.source.slice(gesture.span.end);
    control.focus({ preventScroll: true });
    control.setSelectionRange(gesture.span.start, gesture.span.start + value.length);
    syncEntryInput(entry);
    point = gesture.point;
    updateFormula();
  }
  function cancelFormulaPoint(): void {
    if (!entry) return;
    const control = entry.input;
    if (formulaDrag) {
      const { source, span, previous } = formulaDrag;
      control.value = source;
      control.setSelectionRange(span.start, span.end);
      point = previous;
      formulaDrag = undefined;
    } else {
      const caret = control.selectionEnd;
      control.setSelectionRange(caret, caret);
      point = undefined;
    }
    syncEntryInput(entry);
    updateFormula();
  }
  function isComposing(event: KeyboardEvent): boolean {
    return Boolean(composing || event.isComposing || event.key === 'Process' || event.keyCode === 229);
  }
  formulaBar.addEventListener('focus', () => {
    if (quietFormulaFocus||resultTarget) return;
    if (entry) transferEntryInput(formulaBar);
    else startEntry(formulaBar);
  });
  formulaBar.addEventListener('pointerdown', event => {
    if (!entry || entry.input === formulaBar) return;
    event.preventDefault();
    transferEntryInput(formulaBar);
  });
  cellInput.addEventListener('beforeinput', event => {
    if (entry || !event.inputType.startsWith('insert')) return;
    if (writable() && !writing) startEntry(cellInput, '');
    else event.preventDefault();
  });
  cellInput.addEventListener('paste', event => {
    if (entry || !options.pasteNative) return;
    event.preventDefault();
    app.act(options.pasteNative);
  });
  let directComposition = false;
  for (const control of [cellInput, formulaBar]) {
    control.addEventListener('compositionstart', () => {
      directComposition = control === cellInput && !entry;
      composing = control;
      if (directComposition) startEntry(cellInput, '');
      else if (!entry && control === formulaBar) startEntry(formulaBar);
      refreshFormulaAssistance();
    });
    control.addEventListener('compositionend', event => {
      if (composing !== control) return;
      composing = undefined;
      const cancelled = directComposition && event.data === '';
      directComposition = false;
      queueMicrotask(() => {
        if (entry?.input !== control || composing) return;
        if (cancelled && control.value === '') clearEntry(entry, entry.selection);
        else { trackRichInput(entry); syncEntryInput(entry); refreshFormulaAssistance() }
      });
    });
    control.addEventListener('input', event => {
      if (!entry && control === formulaBar) startEntry(formulaBar, control.value, control.selectionStart ?? undefined);
      if (entry?.input !== control) return;
      if (!composing && event instanceof InputEvent) completion?.typed(control,event);
      if (!composing && !entry.textOnly && /^\+[a-z]/iu.test(control.value)) control.setRangeText('=',0,1,'preserve');
      delete entry.formulaIssue;
      if (!composing) entry.inputTouched = true;
      trackRichInput(entry);
      syncEntryInput(entry);
      point = undefined;
      updateFormula();
    });
    control.addEventListener('blur',()=>queueMicrotask(refreshFormulaAssistance));
    for (const event of ['click', 'keyup', 'selectionchange']) control.addEventListener(event, () => {
      if (entry?.input !== control || composing) return;
      syncEntryInput(entry);
      refreshFormulaAssistance();
    });
    control.addEventListener('keydown', event => {
      if (!entry && control === formulaBar && !isComposing(event) && (event.key === 'Enter' || event.key === 'F2')) {
        startEntry(formulaBar, control.value, control.selectionStart ?? undefined);
        if (event.key==='F2') { event.preventDefault(); return }
      }
      if (entry?.input !== control || writing || isComposing(event)) return;
      if (completion?.handleKey(event)) return;
      if (event.key==='Escape' && assistance?.dismiss()) { event.preventDefault();event.stopPropagation();return }
      if ((event.metaKey || event.ctrlKey) && !event.altKey && !event.shiftKey && event.key.toLowerCase() === 'a') {
        event.preventDefault();
        event.stopPropagation();
        control.select();
        return;
      }
      if (event.key === 'Enter' && event.altKey && !event.metaKey && !event.shiftKey && (!event.ctrlKey || mac)) {
        event.preventDefault();
        event.stopPropagation();
        if (!control.ownerDocument.execCommand('insertText', false, '\n')) {
          control.setRangeText('\n', control.selectionStart, control.selectionEnd, 'end');
          control.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertLineBreak', data: '\n' }));
        }
        return;
      }
      if (event.key === 'F2') {
        event.preventDefault();
        transferEntryInput(control === formulaBar && entry.sheetId === current?.sheet.id ? cellInput : formulaBar);
        return;
      }
      if (!entry.textOnly && !event.altKey && (event.key === 'F4' || event.metaKey && event.key.toLowerCase() === 't')) {
        const start = control.selectionStart ?? 0, end = control.selectionEnd ?? start;
        const origin = entry.selection.active;
        const marked = useR1C1 ? r1c1FormulaReferences(control.value,origin).find(reference=>start>=reference.start && end<=reference.end) : undefined;
        const native = marked ? cycleXlsxFormulaReference('='+marked.reference,1,1+marked.reference.length) : undefined;
        const cycled = marked && native ? { span:{start:marked.addressStart,end:marked.end}, replacement:showR1C1Formula('='+native.replacement,origin).slice(1) }
          : !useR1C1 ? cycleXlsxFormulaReference(control.value,start,end) : undefined;
        if (!cycled) return;
        event.preventDefault();
        control.setRangeText(cycled.replacement, cycled.span.start, cycled.span.end, 'select');
        syncEntryInput(entry);
        refreshFormulaAssistance();
        return;
      }
      if (!['Enter','Escape','Tab'].includes(event.key)) return;
      event.preventDefault();
      event.stopPropagation();
      if (event.key === 'Escape' && cellDrag) { finishCellDrag(false); return }
      if (event.key === 'Escape' && point && !point.adjusting) { cancelFormulaPoint(); return }
      const commit = event.key !== 'Escape';
      // Finishing a cross-sheet point returns to the cell that owns the
      // formula. Enter within a worksheet keeps the usual navigation.
      const returnToOrigin=event.key==='Enter' && current?.sheet.id!==entry.sheetId;
      submitEntry(commit, commit && !returnToOrigin ? inputDestination(entry.selection, event.key === 'Enter' ? 'row' : 'column', event.shiftKey ? -1 : 1) : undefined);
    });
  }
  const observer = new ResizeObserver(schedule);
  installSheetFormulaBarResize(formula, formulaBar, wrapper, options.storage + ':formula-bar', app.language, options.signal, () => {
    revealActiveCell();
    positionCellInput();
    schedule();
  });
  options.signal.addEventListener('abort', () => {
    closeQuickFormat?.();
    observer.disconnect();
    cancelAnimationFrame(frame);
    cancelAnimationFrame(dragFrame);
    if (fillDrag) stopRangePointer(fillDrag);
    if (rangeDrag) stopRangePointer(rangeDrag);
    rangeDrag = fillDrag = undefined;
    const tableGesture = tableResize;
    tableResize = undefined;
    if (tableGesture) stopRangePointer(tableGesture);
    if (cellDrag && grid.hasPointerCapture(cellDrag.pointerId)) grid.releasePointerCapture(cellDrag.pointerId);
    cellDrag = undefined;
    windowRequest?.abort();
    printRequest?.abort();
    summaryRequest?.abort();
    clearTimeout(summaryTimer);
    statistics.bar.remove();
    entryStatus.remove();
    cellErrorStatus.remove();
    calculationStatus?.remove();
    groupStatus.remove();
    filterStatus.remove();
    dateControl?.remove();
    display.remove();
    breaksButton.remove();
    viewCopies.remove();
    statusFullScreen.remove();
    groupBadge.remove();
    gridZoom?.remove();
    for (const pane of panes) {
      pane.zoomTools?.remove();
      pane.cancelChartPreview?.();
    }
  }, { once: true });
  refresh();
  if(options.companion&&window.mokrew?.onSheetScroll&&app.localRuntime){
    // Synchronous scrolling is relative. Each side may be inspecting a different
    // row/column when linking is enabled. Use logical positions, including beyond
    // Chromium's native scroll cap, and never echo a received movement.
    let linked=false;
    const origins=new WeakMap<GridPane,{x:number;y:number}>();
    const remember=()=>{for(const pane of panes)origins.set(pane,{x:scrollX(pane),y:scrollY(pane)})};
    bindSheetViewport({
      zoom:()=>{
        const input=(activePane?.zoomTools??gridZoom)?.querySelector<HTMLInputElement>('input[data-zoom]');
        return input?parseFloat(input.value):undefined;
      },
      setZoom:value=>{setMagnification(value);remember()},
      link:value=>{linked=value;remember()},
      move:(x,y)=>{
        if(!linked||!activePane||grid.hidden)return;
        movePane(activePane,scrollX(activePane)+x,scrollY(activePane)+y);
        remember();
        schedule();
      },
    },options.signal);
    wrapper.addEventListener('scroll',event=>{
      const pane=activePane;
      if(!linked||!pane||pane.scroller!==event.target||grid.hidden)return;
      const last=origins.get(pane);
      remember();
      if(!last)return;
      const x=scrollX(pane)-last.x,y=scrollY(pane)-last.y;
      if(x||y)void window.mokrew?.sheetWindow?.('scroll',{x,y});
    },true);
  }

  return {
    restoreDrawing() {
      const target=options.retainDrawing;
      if (!target || current?.sheet.id !== target.sheet) return;
      const node=[...drawingActivators.keys()].find(item=>(target.previous
        ? !target.previous.includes(item.dataset.drawingId??'')
        : item.dataset.drawingId===target.id));
      if (!node) return;
      drawingActivators.get(node)?.();
      if (target.previous) {
        if (node.isConnected) node.focus({preventScroll:true});
        else pendingDrawingFocus=node;
      }
    },
    cropSelectedPicture: () => drawnSelection?.editor?.startCrop(),
    retry(sheetId: string, cell: string, attempted: string) {
      queueMicrotask(() => {
        const selected = currentEntry();
        if (selected?.sheetId !== sheetId || selected.cell !== cell || options.signal.aborted) return;
        startEntry(formulaBar, attempted);
        formulaBar.select();
      });
    },
    locate,selectCellsByCondition,selectObjects:objectSelection.arm,
    selectAreas(refs:string[]) {
      if(!current||entry||writing||!refs.length||refs.length>64)return;
      const [first,...additional]=refs.map(sheetRange).filter(a=>a!==undefined);
      if(!first||additional.length!==refs.length-1||[first,...additional].some(a=>!selectable(a.start)||!selectable(a.end)))return;
      active=anchorOf(first.start);
      selectBounds(first.start,first.end,additional);
      revealActiveCell();
      schedule();
    },
    activate(sheetId: string) {
      const match=available.find(item=>item.sheet.id===sheetId);
      if (match) changeSheet(match.index);
    },
    refreshComparison() { if (!options.signal.aborted) schedule() },
    refreshClipboard,beginCameraPlacement,
    refreshLiveValues() { lastWindow = ''; if (!options.signal.aborted) schedule() },
    selectionAnchor,
    setParticipants(next: SheetParticipant[]) {
      if (JSON.stringify(peers) === JSON.stringify(next)) return;
      peers = next;
      paintPeers();
    },
    restoreSelection,
    focus: focusGrid,
    cycleFocus,
    restoreObjectFocus() {
      if (drawnSelection?.node.isConnected) drawnSelection.node.focus({preventScroll:true});
      else focusGrid();
    },
    offerFillChoice(choice: SheetGestureFill) {
      fillChoice = choice;
      if (latestSelection?.sheet === choice.sheet) updateFormula();
    },
    offerPasteChoice(choice: SheetPasteChoice) {
      pasteChoice = choice;
      if (latestSelection?.sheet===choice.sheet) {
        if (selectedRanges[0]===choice.range && !sheetRangeAxis(selectionBox(origin,extent))) navigatedWithin=active;
        updateFormula();
      }
    },
    offerPainterChoice(choice:PainterChoice) {
      painterChoice=choice;
      if (latestSelection?.sheet===choice.sheet) updateFormula();
    },
    setPainter(source?: SheetFormatPainter) {
      if (source===paintSource) return;
      painterChoice=undefined;
      paintSource = source;
      if (source) grid.dataset.formatPainter = source.persistent ? 'persistent' : 'once';
      else delete grid.dataset.formatPainter;
      refreshClipboard();
      updateFormula();
    },
    restoreViewport() {
      if (print || initialPanePositions || options.signal.aborted) return;
      for (const pane of panes) {
        if (!pane.scroller.clientWidth || !pane.scroller.clientHeight) continue;
        if (scrollX(pane) !== pane.lastX) moveX(pane,pane.lastX);
        if (scrollY(pane) !== pane.lastY) moveY(pane,pane.lastY);
      }
      schedule();
    },
    remember() {
      if (cellDrag) finishCellDrag(false);
      clearFillDrag();
      clearRangeDrag();
      clearTableResize();
      rememberGrid();
    },
    formulaViewport() {
      if (!current || !activePane || print) return undefined;
      const panes = frozenPanes();
      const row = axes.rows.at(panes.row ? 0 : scrollY(activePane));
      const column = axes.columns.at(panes.column ? 0 : scrollX(activePane));
      return { sheetId: current.sheet.id, reference: address({ row, column }) };
    },
    trace(areas: readonly SheetTrace[]) {
      traces = areas;
      for (const cell of grid.querySelectorAll<HTMLElement>('td[data-row][data-column]')) {
        markTrace(cell, { row: Number(cell.dataset.row), column: Number(cell.dataset.column) });
      }
      for (const pane of panes) paintTraceArrows(pane);
      paintTraceNavigation();
    },
    outlineChange(command:Fields){return outlineChange(current?.sheet,command)},
    showOutlineResult(change:OutlineChange){
      if(!current || current.sheet.id!==change.id)return;
      dismissOutlineNotice?.();
      dismissOutlineNotice=showOutlineNotice(grid,change,current.sheet,label,detail=>{
        const visible=(axis:typeof axes.rows,index:number)=>{
          if(axis.size(index)>0)return index;
          const start=axis.offset(index);
          return axis.at(start<axis.total?start:start-0.01);
        };
        const row=visible(axes.rows,detail.axis==='row'?detail.last:active.row);
        const column=visible(axes.columns,detail.axis==='column'?detail.last:active.column);
        if(axes.rows.size(row)&&axes.columns.size(column)&&selectable({row,column}))return address({row,column});
        return undefined;
      },cell=>{
        if(entry||writing||composing||options.signal.aborted||current?.sheet.id!==change.id)return;
        if(cell)locate(change.id,cell);
        focusGrid();
      },options.signal);
    },
    showValidationInfo({sheet,cell,title,message}:{sheet:string;cell:string;title:string;message:string}){
      if(options.signal.aborted||sheet!==current?.sheet.id)return;
      notice?.dismiss();
      const node=element('div','sheet-validation-information');
      node.dataset.cell=cell;
      node.setAttribute('role','status');
      const events=new AbortController();
      const dismiss=()=>{
        events.abort();node.remove();
        if(notice?.node===node)notice=undefined;
      };
      notice={sheet,cell,node,dismiss};
      const zh=app.language.startsWith('zh');
      node.append(icon('info'),element('strong','',title||(zh?'数据验证提示':'Data validation information')),
        button(zh?'关闭提示':'Close message',dismiss,'x'),
        element('span','',message||(zh?'输入与该单元格的验证规则不符。':'The value does not meet this cell’s validation rule.')));
      grid.append(node);
      positionNotice();
      document.addEventListener('pointerdown',event=>{if(!(event.target instanceof Node)||!node.contains(event.target))dismiss()},
        {capture:true,signal:events.signal});
      document.addEventListener('keydown',event=>{
        if(event.key==='Escape'){event.stopImmediatePropagation();event.preventDefault()}
        dismiss();
      },{capture:true,signal:events.signal});
      options.signal.addEventListener('abort',dismiss,{once:true,signal:events.signal});
    },
    circleInvalid(sheetId:string,enabled:boolean){
      if(sheetId!==current?.sheet.id)return;
      if(enabled)circledSheets.add(sheetId);
      else circledSheets.delete(sheetId);
      paintValidationCircles();
      focusGrid();
    },
    previewConditional(sheetId: string, rule?: SheetConditionalRule) {
      conditionalPreview = rule ? { sheetId, id: rule.id, ...(rule.id==='preset' && {preset:rule}),ranges: rule.ranges.map(sheetRange).filter(range => range !== undefined) } : undefined;
      for (const cell of grid.querySelectorAll<HTMLElement>('td[data-row][data-column]')) {
        markConditionalPreview(cell, { row: Number(cell.dataset.row), column: Number(cell.dataset.column) }, cells.get(cell.dataset.cell ?? ''));
      }
    },
    previewFormat(selection?:SheetSelection,paint?:NonNullable<Cell['style']>) {
      formatPreview = selection && paint && selection.sheet===current?.sheet.id && !entry && !writing
        ? {sheet:selection.sheet,paint,ranges:(selection.ranges ?? [selection.range]).flatMap(range=>sheetRange(range) ?? [])} : undefined;
      for (const cell of grid.querySelectorAll<HTMLTableCellElement>('td[data-row][data-column]')) {
        markFormatPreview(cell,{row:Number(cell.dataset.row),column:Number(cell.dataset.column)},cells.get(cell.dataset.cell ?? ''));
      }
    },
    autoSum,insertFunction,pickName,
    spellingCell(sheetId:string,reference:string){
      const next=sheetAddress(reference);
      if(!next||!selectable(next)||current?.sheet.id!==sheetId||entry||wizardSheet)return;
      if(selectedRanges.some(ref=>{
        const bounds=sheetRange(ref);
        return bounds&&next.row>=bounds.start.row&&next.row<=bounds.end.row&&next.column>=bounds.start.column&&next.column<=bounds.end.column;
      })){
        active=anchorOf(next);
        revealActiveCell();
        updateFormula();
        rememberGrid();
      }else choose(next,true);
      schedule();
    },
    previewSort:(range:string)=>{
      const preview=sheetRange(range);
      sortPreview=preview;
      updateFormula();
      return ()=>{
        if(sortPreview!==preview)return;
        sortPreview=undefined;
        if(!options.signal.aborted)updateFormula();
      };
    },
    pickExistingText(cell:HTMLElement) {
      const target=currentEntry();
      if(!target?.writable||entry||writing||composing||print)return;
      const same=()=>!options.signal.aborted&&!writing&&!entry&&!composing&&current?.sheet.id===target.sheetId&&address(active)===target.cell;
      app.act(async()=>{
        const request={cell:target.cell,sheet:target.sheetId,english:!app.language.startsWith('zh')};
        const result=await options.read(validationList.hidden?
          {...request,view:'selection-region',ranges:[target.cell],columnEntries:true}:
          {...request,view:'validationOptions',pickExisting:true},options.signal);
        if(!same()||!cell.isConnected)return;
        const entries=isList(result.entries)?result.entries.map(String):[];
        const index=entries.indexOf(target.original);
        const choose=(value:string)=>{
          if(!same())return;
          startEntry(cellInput,value);
          if(!entry)return;
          entry.textOnly=true;
          submitEntry(true);
        };
        const show=(start:number)=>{
          const items:MenuAction[]=entries.slice(start,start+100).map(value=>({label:value,checked:value===target.original,run:()=>choose(value)}));
          if(start>0)items.unshift({label:app.tr('previousPage'),icon:'chevron-left',run:()=>show(start-100)});
          if(start+100<entries.length)items.push({label:app.tr('nextPage'),icon:'chevron-right',run:()=>show(start+100)});
          const active=index<start||index>=start+100?0:index-start+Number(start>0);
          app.popups.menu(cell,items.length?items:[{label:label('没有可选的文本','No text entries available'),disabled:true,run:()=>{}}],
            {initialFocus:active});
        };
        show(Math.floor(Math.max(0,index)/100)*100);
      });
    },
    drawingGrid:()=>grid,
    tabSize,setTabSize,openSheetMenu:(anchor:HTMLElement)=>options.sheetTools?.(anchor,current?.sheet),
    reviewVisibility,groupedSheets:()=>[...group],
    showLines:()=>showPageBreaks||pageLines,
    viewMode:(mode:'breaks'|'lines'|'print')=>{
      if(mode==='print')setPrint(true);
      else if(mode==='breaks')changePageBreakView(true);
      else {
        if(showPageBreaks)return;
        pageLines=!pageLines;
        localStorage.setItem(linesKey,String(pageLines));
        changePageBreakView(false);
      }
    },
    print: () => setPrint(true),
    insertSymbol(value:string) {
      if(!entry)startEntry(showBar?formulaBar:cellInput);
      if(!entry||writing||composing||!entry.writable)return;
      const target=entry.input;
      target.focus({preventScroll:true});
      target.setRangeText(value,target.selectionStart,target.selectionEnd,'end');
      target.dispatchEvent(new InputEvent('input',{bubbles:true,inputType:'insertText',data:value}));
    },
    pickLocalRange(change:(value:string)=>void, includeSheet=false) {
      if (entry || wizardSheet || !current || writing) return;
      const paper=print;
      if(paper)setPrint(false);
      const initial=selectionAnchor();
      if (!initial)return;
      wizardSheet=initial.sheet;
      pickRange=value=>{if (includeSheet || !value.includes('!'))change(value)};
      if (chartRanges)paintChartRanges();
      return ()=>{
        wizardSheet=undefined;
        pickRange=undefined;
        restoreSelection(initial);
        if(chartRanges)paintChartRanges();
        if(paper)setPrint(true);
      };
    },
    commitInput: () => finishEntry(true),
    hasDraft: () => Boolean(entry),
    hasComposition: () => Boolean(composing),
  };
}
