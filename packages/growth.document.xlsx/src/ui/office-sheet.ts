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
import type { ChartChange } from './sheet-chart-options.js';
import { tableKeys, omitUndefined, optionalField, itemAt, isList, numeric, object, records, solidColor, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { EditOf, SelectedDrawing, SingleEdit, SourceCommand, SpreadsheetEdit, SheetWorkbench, SheetSelection, SheetSelectionEdit, SheetFillEdit } from './sheet-workbench.js';
import { readOutlineGroups } from './sheet-action-results.js';
import { readSheetLayout, readGridTypeface } from './sheet-grid-results.js';
import { readPathListing } from '@mokrew/contracts/action-results';
import { isStringList } from './sheet-inputs.js';
import { worksheetScreen, worksheetSplitAt } from './sheet-screen.js';
import { sheetPictureTools } from './sheet-picture-tools.js';
import { sheetAdvancedSplit } from './sheet-advanced-split.js';
import { sheetBlankRows } from './sheet-blank-rows.js';
import { chartControls } from './sheet-chart-controls.js';
import { openSheetRangeSharing, openSheetSurveyIntake } from './sheet-distribution.js';
import { cancelHeaderFreeze, queueHeaderFreeze } from './sheet-freeze.js';
import { sheetMatchTools } from './sheet-match-tools.js';
import { askMerge, mergePreference, mergeSettings } from './sheet-merge-actions.js';
import { openSheetNames, createNamesFromLabels } from './sheet-names.js';
import { formControlDeletion, sheetObjectRemoval } from './sheet-object-removal.js';
import { sheetOrganizeTools } from './sheet-organize-tools.js';
import { sheetPictureEffects } from './sheet-picture-effects.js';
import { sheetPictureOcr } from './sheet-picture-ocr.js';
import { openSpellingLanguage, openProofTools } from './sheet-proof-tools.js';
import { seriesTools } from './sheet-series.js';
import { openSheetSort, warnSortScope } from './sheet-sorting.js';
import { editableXlsxFormula } from '@mokrew/xlsx-shared/formula-entry';
import { tableStyleTools, tableStyleGallery } from './sheet-table-styles.js';
import { openSheetXmlMaps } from './sheet-xml-maps.js';
import {conditionalMenu} from './sheet-conditional-tools.js';
import {axisMenu} from './sheet-axes-menu.js';
import {sheetOutlineActions} from './sheet-outline-tools.js';
import {sheetDuplicates} from './sheet-duplicates.js';
import {sheetCompressCopy} from './sheet-compress-copy.js';
import {sheetPdfImport} from './sheet-pdf-import.js';
import {cropGallery} from './sheet-picture-crop.js';
import {pictureColors} from './sheet-picture-colors.js';
import {sheetPictureImport} from './sheet-picture-import.js';
import {sheetPictureExport} from './sheet-picture-export.js';
import {sheetCopyTools} from './sheet-copy-tools.js';
import {sheetDiagonalHeader} from './sheet-diagonal-header.js';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import { sheetFileLinks } from './sheet-file-links.js';
import {workbookTools} from './sheet-local-data.js';
import {windowTools} from './sheet-desktop.js';
import {diagramTool} from './sheet-diagram.js';
import {mathTool} from './sheet-math-object.js';
import {localSheetPanels} from './sheet-local-panels.js';
import {objectFonts} from './sheet-object-format.js';
import {borderDrawingMenu} from './sheet-border-pen.js';
import { openTableSlicerInsertion,openReportConnections } from './sheet-pivot-slicer-editor.js';
import { pivotActions } from './sheet-pivot-actions.js';
import { sheetAnnotationTools } from './sheet-annotation-tools.js';
import { sheetFormulaTools } from './sheet-formula-tools.js';
import { reviewHiddenRows } from './sheet-filter-visibility.js';
import { rangeOperations } from './sheet-range-tools.js';
import { worksheetDrawingTools,sheetTaskPanes } from './sheet-object-tools.js';
import { shapeTools } from './sheet-shape-gallery.js';
import { categories, commonFunctions, functions } from './sheet-function-catalog.js';
import { protectionAction } from './sheet-protection.js';
import { changeChartGallery, sheetChartStyleStrip, sheetChartOptions, openQuickChart, quickChartGallery, dashboardSnapshot } from './sheet-chart-options.js';
import { openSheetPageSetup,previousMargins,worksheetPaperSizes, type RangePicker } from './sheet-page-setup.js';
import { tableEditControls } from './sheet-table-edit.js';
import { editAllowedRanges } from './sheet-tool-controls.js';
import type { createSheetClipboard } from './sheet-clipboard.js';
import { intersectsSheetMerge, sheetAddress, sheetAxes, sheetDrawingBox, sheetColumn, sheetRowPoints, sheetLimits, sheetRange, sheetPaperDimensions } from '@mokrew/document/sheet-layout';

import { splitTool, moneyFormat, numberActions, stepSize } from './sheet-style-actions.js';
import { icon, input, element, button } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { OfficeField, OfficeOption, OfficeTab } from '@mokrew/document/ui/office-ribbon';
import { alignments } from '@mokrew/document/ui/office-workbench';
import type { SheetDataTool } from './sheet-data-tools.js';
import { sheetAxisFit, sheetAxisSizes, sheetAxisVisibility, sheetColumnFieldWidth } from './sheet-dimensions.js';
import type { SheetAxis } from './sheet-dimensions.js';
import { type SheetReviewRequest } from './sheet-review.js';
import { openSheetCsvImport } from './sheet-csv-import.js';
import { numericFilterCriteria } from './sheet-filter-tools.js';
import {sparklineTab} from './sheet-sparkline-tools.js';
import { localFileTools,sparklineTool,symbolTool,worksheetIcons } from './sheet-insertion-tools.js';
import { type SheetMenuExtras, clearSheetSelection, editSheetHyperlink, sheetFontControls, sheetCopyControl, sheetPasteControl, sheetSelectionStyle, sheetStyleButton, sheetStyleSelect } from './sheet-edit-controls.js';
import { sheetFormatPicker } from './sheet-format-pickers.js';
import type { SheetPalette } from './sheet-format-pickers.js';
import { sheetNumberField } from './sheet-number-field.js';

const numberFormats: readonly [string,Caption,string][] = [
  ['General', ['常规','General'],'list'],
  ['0.00', ['数值','Number'],'hash'],
  [moneyFormat('¥',false), ['货币','Currency'],'coins'],
  [moneyFormat('¥',true), ['会计专用','Accounting'],'calculator'],
  ['yyyy/m/d', ['短日期','Short date'],'calendar-days'],
  ['yyyy"年"m"月"d"日"', ['长日期','Long date'],'calendar-days'],
  ['hh:mm:ss', ['时间','Time'],'clock'],
  ['0.00%', ['百分比','Percent'],'percent'],
  ['# ?/?', ['分数','Fraction'],'divide'],
  ['0.00E+00', ['科学记数','Scientific'],'superscript'],
  ['@', ['文本','Text'],'type'],
];
const drawingShapes: readonly OfficeOption[] = [
  ['rect',['矩形','Rectangle']], ['roundRect',['圆角矩形','Rounded rectangle']], ['ellipse',['椭圆','Ellipse']],
  ['triangle',['三角形','Triangle']], ['diamond',['菱形','Diamond']], ['rightArrow',['右箭头','Right arrow']],
];
const drawingTextPresets: readonly OfficeOption[] = [
  ['textArchUp',['上弧','Arch up']], ['textArchDown',['下弧','Arch down']], ['textWave1',['波浪','Wave']],
];
const yesNo: readonly OfficeOption[] = [['yes', ['是', 'Yes']], ['no', ['否', 'No']]];
const chartTypes: readonly OfficeOption[] = [
  ['bar', ['柱状图', 'Column']], ['horizontalBar', ['条形图', 'Bar']], ['line', ['折线图', 'Line']],
  ['pie', ['饼图', 'Pie']], ['area', ['面积图', 'Area']], ['scatter', ['散点图', 'Scatter']],
  ['radar', ['雷达图', 'Radar']],['stock',['股价图','Stock']],['combo',['组合图','Combo']],
];
const categoryAxes: readonly OfficeOption[] = [['category', ['类别轴', 'Category axis']], ['date', ['日期轴', 'Date axis']]];
const valueAxis = [['primary', ['主坐标轴', 'Primary axis']], ['secondary', ['次坐标轴', 'Secondary axis']]] as const;
const legendOptions: readonly OfficeOption[] = [['none', ['隐藏', 'Hidden']], ['b', ['底部', 'Bottom']], ['t', ['顶部', 'Top']],
  ['l', ['左侧', 'Left']], ['r', ['右侧', 'Right']]];
const labelPositions: readonly OfficeOption[] = [['ctr', ['居中', 'Center']], ['inEnd', ['内侧末端', 'Inside end']],
  ['outEnd', ['外侧末端', 'Outside end']], ['t', ['上方', 'Above']], ['b', ['下方', 'Below']]];
const rotations: readonly OfficeOption[] = [
  ['0', ['水平方向', 'Horizontal']], ['45', ['向上旋转 45°', 'Rotate up 45°']], ['135', ['向下旋转 45°', 'Rotate down 45°']],
  ['90', ['向上旋转 90°', 'Rotate up 90°']], ['180', ['向下旋转 90°', 'Rotate down 90°']], ['255', ['纵向文字', 'Stacked text']],
];
const themeFonts=[
  {name:'Office',major:'Calibri Light',minor:'Calibri',eastAsian:'等线'},
  {name:'Georgia',major:'Georgia',minor:'Arial',eastAsian:'宋体'},
  {name:'Verdana',major:'Verdana',minor:'Tahoma',eastAsian:'微软雅黑'},
];
const themeEffects=['Plain','Soft','Deep'];
const themePalettes: { name: Caption; accent: string[] }[] = [
  { name: ['Office', 'Office'], accent: ['4472C4','ED7D31','A5A5A5','FFC000','5B9BD5','70AD47'] },
  { name: ['海岸', 'Coast'], accent: ['1F728A','914C4C','4D7E6B','D39C44','637EAD','8C5B88'] },
  { name: ['暖土', 'Clay'], accent: ['A55337','5A7564','917352','C68144','597385','885E74'] },
];

export type SheetAuditAction = 'precedents' | 'dependents' | 'errors' | 'clear' | 'clearPrecedents' | 'clearDependents';

export function sheetRibbon(view: SheetWorkbench, sheets: Fields[], selected: () => SheetSelection | undefined, drawing: SelectedDrawing | undefined, calculation: Fields,
  namedStyles: Fields[], theme: Fields, workbookProtection: Fields, definedNames: () => Fields[], dateSystem: () => '1900' | '1904',
  audit: (action: SheetAuditAction, anchor: HTMLElement, list?:boolean) => void, hasTrace: boolean,
  editNumberFormat: (anchor: HTMLElement, selection: SheetSelection) => void,
  editCellFormat: (anchor: HTMLElement, selection: SheetSelection, tab:string) => void,
  editDataValidation: (anchor: HTMLElement, selection: SheetSelection,quick?:boolean|'circle'|'clearCircles') => void,
  conditionalFormat: (anchor: HTMLElement, selection: SheetSelection) => void,
  dataTool: (mode: SheetDataTool, anchor: HTMLElement, selection: SheetSelection) => void,
  revisionHistory: ((anchor: HTMLElement) => void) | undefined,
  annotations: { open(anchor: HTMLElement, mode: SheetReviewRequest): void; available: boolean },
  transformSelection: (edit: SheetSelectionEdit) => Promise<void>,
  clipboard: ReturnType<typeof createSheetClipboard>, fillSelection: (edit: SheetFillEdit) => Promise<void>,
  painter: { mode?: 'once'|'persistent'; toggle(selection: SheetSelection,persistent?: boolean): void },
  cropPicture: (() => void) | undefined,palette:SheetPalette,formulaTools:{previewSort:(range:string)=>(()=>void)|undefined;sort:(fields:EditOf<'sheet.sortRange'>,undoRange?:string)=>Promise<void>;insert:(category?:string,name?:string)=>void;names:(anchor:HTMLElement)=>void;sum:(fn?:string)=>void;pick:RangePicker;pickSheet:RangePicker;selectAreas:(refs:string[])=>void;symbol:(value:string)=>void;locate:(id:string,ref:string)=>void;
    goTo:()=>void;selectObjects:()=>void;reviewVisibility:(toggle?:boolean)=>boolean; groupedSheets:()=>string[]; openSheetMenu:(a:HTMLElement)=>void;
    viewMode:(mode:'breaks'|'lines'|'print')=>void;showLines:()=>boolean;
    drawingGrid:()=>HTMLElement|undefined;read:(fields:Fields)=>Promise<Fields>;pageHeadings:(fields:Fields)=>Promise<Fields>;pictureUrl:(resource:string)=>Promise<string>}, bindFilter:(toggle:()=>void,extras:SheetMenuExtras)=>void): OfficeTab[] {
  const tools = view.tools;
  const reviewAction = (caption: Caption, icon: string, mode: SheetReviewRequest, disabled = false) =>
    tools.action(caption, icon, anchor => annotations.open(anchor, mode), { disabled });
  const target = selected();
  const sheetId = target?.sheet ?? '';
  const singleSortTarget = Boolean(sheetId) && (target?.ranges?.length ?? 1) === 1;
  const sheet = sheets.find(entry => entry.id === sheetId) ?? {};
  // Blank cells have no explicit font. Read the workbook's Normal style for
  // ribbon feedback without materializing a cell or editing the selection.
  const normal = object(namedStyles.find(item => item.builtinId === 0 || item.name === 'Normal')?.preview);
  const style: Fields = { fontFamily: normal.fontFamily, fontSize: normal.fontSize, ...target?.style };
  const mixedStyle = (field:string) => target?.mixedStyles?.includes(field) === true;
  const structureLocked = workbookProtection.lockStructure === true;
  const sheetProtection = object(sheet.protection);
  const sheetProtected = sheetProtection.sheet === true;
  const taskPanes=sheetTaskPanes(view,sheet,formulaTools.drawingGrid,sheetProtected,formulaTools.locate,drawing);
  const displayCheck=(control:HTMLButtonElement)=>{
    control.classList.add('worksheet-view-check');
    return control;
  };
  const autoSum = () => tools.action(['自动求和','AutoSum'],'sigma',() => {
    const current = selected();
    if (!current) return;
    if (current.ranges && current.ranges.length>1)
      dispatch(command('autoSumSelection',{sheetId:current.sheet,ranges:current.ranges}));
    else if (current.range===current.cell || current.range===current.cell+':'+current.cell) formulaTools.sum();
    else dispatch(command('autoSumSelection',{sheetId:current.sheet,range:current.range}));
  },{disabled:!sheetId || sheetProtected});
  const aggregate=(home=true)=>tools.menu(['常用函数','Common functions'],'chevron-down',([
    ['SUM','求和'],['AVERAGE','平均值'],['COUNT','计数'],['MAX','最大值'],['MIN','最小值'],
  ] as const).map(([fn,caption])=>({label:tools.label([caption,fn]),disabled:!singleSortTarget||sheetProtected,
    run:()=>formulaTools.sum(fn) } )).concat([
    ...(home?[{label:tools.label(['条件统计','Conditional summary']),disabled:!singleSortTarget||sheetProtected,run:()=>formulaTools.insert('conditional','COUNTIF')}]:[]),
    {label:tools.label(['其他函数…','More functions…']),disabled:!sheetId,run:()=>formulaTools.insert()}]),true,'position');
  const library=Object.entries(categories);
  const functionMenu=(id:string)=>functions.filter(fn=>fn.category===id).map(fn=>({
    label:fn.name,run:()=>formulaTools.insert(id,fn.name),disabled:!sheetId,
  }));
  const templates=()=>tools.action(['函数模板','Function templates'],'book-open',()=>formulaTools.insert('templates','SUMIF'),{disabled:!sheetId});
  const editRanges=(anchor:HTMLElement,manage=false)=>{
    if(!sheetId)return;
    editAllowedRanges(view,anchor,sheetId,records(sheet.protectedRanges),range,sheetProtected,
      ref=>formulaTools.locate(sheetId,ref),formulaTools.pick,manage);
  };
  const viewState = object(sheet.view);
  const range = target?.range ?? 'A1';
  const cell = target?.cell ?? 'A1';
  const rangePair = range.split(':');
  const first = sheetAddress(itemAt(rangePair, 0)) ?? { row: 1, column: 1 };
  const last = sheetAddress(rangePair.at(-1)??'') ?? first;
  const command = <K extends string, const Payload extends object>(kind: K, fields: Payload) => ({ kind: `sheet.${kind}` as const, sheetId, ...fields });
  const rangeCommand = <K extends string, const Payload extends object>(kind: K, fields: Payload) => command(kind, { range, ...fields });
  const styleCommand = (changes: Fields | null) => {
    const selection = selected();
    const protection = selection?.sheet===sheetId ? sheetProtection : object(sheets.find(item=>item.id===selection?.sheet)?.protection);
    return sheetSelectionStyle(selection,protection,changes);
  };
  const dispatch = (fields: SpreadsheetEdit | undefined) => { if (fields) tools.app.act(() => tools.dispatch(fields)) };
  const field = <K extends string>(id: K, label: Caption, value = '', type = 'text', options?: readonly OfficeOption[]) => ({ id, label, value, type, ...(options && { options }) });
  function sort(anchor:HTMLElement,mode:'quick'|'dialog'|'range'|'levels',order:'ascending'|'descending'='ascending'):void {
    const selection=selected();
    if(!selection||(selection.ranges?.length??1)!==1||!canSort)return;
    const position=anchor.getBoundingClientRect();
    const ribbon=mode==='quick'||mode==='dialog';
    const valid=()=>{
      const latest=selected();
      return latest?.sheet===selection.sheet&&latest.range===selection.range&&latest.cell===selection.cell;
    };
    tools.app.act(async()=>{
      const proposal=await view.sheetData('selection-sort',{sheet:selection.sheet,ranges:[selection.range],
        cell:selection.cell,sortDialog:ribbon});
      if(!valid())return;
      if(proposal.blocked==='table-boundary')throw new Error(tools.label(['选区超出表格边界。','The selection crosses a table boundary.']));
      const saved=object(proposal.saved??sheet.sortState??object(sheet.autoFilter).sortState);
      const open=(targetRange:string)=>{
        if(!valid())return;
        const structured=!!table&&(targetRange===tableArea||targetRange===table.range);
        const sortingRange=structured&&tableBounds?sheetColumn(tableBounds.start.column)+tableBounds.start.row+':'+
          sheetColumn(tableBounds.end.column)+(tableBounds.end.row-Number(table?.totalsRowCount??0)):targetRange;
        const bounds=sheetRange(sortingRange);
        if(!bounds||overlapsPivot(sortingRange)){
          tools.app.act(async()=>{throw new Error(tools.label(['请使用透视表内的排序。','Sort using the PivotTable controls.']))});
          return;
        }
        const column=selection.column>=bounds.start.column&&selection.column<=bounds.end.column?selection.column:bounds.start.column;
        const number=column-bounds.start.column+1;
        const tableId=structured?stringValue(table?.id):undefined;
        const matches=sortingRange===proposal.headerRange;
        const headers=structured?records(table?.columns).map(c=>stringValue(c.name))
          :matches?records(proposal.headers).map(c=>stringValue(c.value)):[];
        const hasHeader=structured?table?.headerRowCount!==0:matches&&proposal.hasHeader===true;
        const commit=(fields:EditOf<'sheet.sortRange'>)=>{
          if(!valid())throw new Error(tools.label(['选区已变化，请重新打开排序。','The selection changed. Reopen Sort.']));
          return formulaTools.sort(fields,ribbon?sortingRange:undefined);
        };
        if(mode==='quick'){
          tools.app.act(async()=>{
            if(bounds.end.row<=bounds.start.row)throw new Error(tools.label(['请至少选择两行。','Select at least two rows.']));
            await commit(command('sortRange',{range:sortingRange,hasHeader,keys:[{column:number,order}],...(tableId&&{tableId})}));
          });
          return;
        }
        if(mode!=='range'){
          const body=sheetColumn(bounds.start.column)+(bounds.start.row+1)+':'+sheetColumn(bounds.end.column)+bounds.end.row;
          const restore=Boolean(saved.reference===sortingRange||saved.reference===body)&&!saved.columnSort;
          const firstCondition=records(saved.conditions)[0];
          const remembered=restore&&firstCondition&&sheetRange(stringValue(firstCondition.reference));
          openSheetSort(tools.app,{sheetId:selection.sheet,range:sortingRange,...optionalField('tableId', tableId),headers,saved:restore?saved:{},preview:formulaTools.previewSort,
            hasHeader:structured?hasHeader:remembered?remembered.start.row>bounds.start.row:mode==='levels'||hasHeader,
            palette:(column,hasHeader)=>view.sheetData('selection-sort',{sheet:selection.sheet,palette:true,range:sortingRange,column,hasHeader}),
            dispatch:commit});
          return;
        }
        const fields = [
          field('range', ['区域', 'Range'], sortingRange),
          field('column', ['区域内列号', 'Column in range'], String(number), 'number'),
          field('order', ['顺序', 'Order'], 'ascending', 'text', [['ascending', ['升序', 'Ascending']], ['descending', ['降序', 'Descending']]]),
          field('header', ['首行为标题', 'Header row'], bounds && bounds.end.row > bounds.start.row ? 'yes' : 'no', 'text', yesNo),
        ];
        tools.app.form(position, fields.map(({ options, ...spec }) => ({ ...spec, label: tools.label(spec.label),
          ...(options && { options: options.map(([value, caption]) => ({ value, label: tools.label(caption) })) }),
        })), values => tools.dispatch({ kind: 'sheet.sortRange', sheetId: selection.sheet, range: values.range ?? sortingRange,
          keys: [{ column: Number(values.column), order: values.order==='descending'?'descending':'ascending' }], hasHeader: values.header === 'yes' }));
      };

      const expanded=stringValue(proposal.expanded);
      const current=stringValue(proposal.range);
      if(!current&&ribbon)throw new Error(tools.label(['请选择要排序的数据。','Select data to sort.']));
      const range=current||selection.range;
      if(!expanded||expanded===range||(ribbon&&!selection.range.includes(':'))){open(expanded||range);return}
      if(ribbon){warnSortScope(tools.app,range,expanded,open);return}
      tools.app.popups.menu(position,[
        {label:tools.label(['扩展到 '+expanded,'Expand to '+expanded]),icon:'table-2',run:()=>open(expanded)},
        {label:tools.label(['仅排序 '+range,'Sort only '+range]),icon:'square-dashed',run:()=>open(range)},
      ],{caption:tools.label(['排序范围','Sort scope'])});
    });
  }
  const sparklineTypes = [
    ['line',['折线','Line']], ['column',['柱形','Column']], ['stacked',['盈亏','Win/loss']],
  ] as const;
  const pivot = target && records(sheet.pivotReports).map(report => sheetRange(stringValue(report.reference))).find(bounds => {
    return bounds && target.row >= bounds.start.row && target.row <= bounds.end.row
      && target.column >= bounds.start.column && target.column <= bounds.end.column;
  });
  const inPivot = Boolean(pivot);
  const launchTool = (mode: SheetDataTool, caption: Caption, icon: string) => tools.action(caption, icon, anchor => {
    const selection = selected();
    if (selection) dataTool(mode, anchor, selection);
  }, { disabled: !sheetId || (mode === 'pivotDetails' || mode === 'pivotFields' || mode === 'pivotDock' || mode === 'pivotDesign' || mode === 'pivotFieldFilter' || mode === 'pivotSlicer')
    && !inPivot || mode==='pivotChart' && (!singleSortTarget || sheetProtected) || mode==='formulaSteps'&&!target?.value.startsWith('=') || mode === 'spelling' && !window.mokrew?.checkSpelling });
  const filterRange = stringValue(object(sheet.autoFilter).reference) || range;
  const filterScope = field('range', ['区域', 'Range'], filterRange);
  const filterColumn = field('column', ['区域内列号', 'Column in range'],
    String(Math.max(1, first.column - (sheetAddress(filterRange.split(':')[0] ?? '')?.column ?? first.column) + 1)), 'number');
  const sheetName = stringValue(sheet.name);
  const escaped = "'" + sheetName.replace(/'/g, "''") + "'!";
  const abs = (address: string) => address.replace(/^([A-Z]+)([0-9]+)$/u, '$$$1$$$2');
  const showPage=(index=0)=>openSheetPageSetup(tools.app,sheet,sheets,range,formulaTools.pick,edit=>tools.dispatch(edit),formulaTools,index);
  const pageDialog=()=>tools.action(['页面设置','Page Setup'],'file-cog',()=>showPage(),{disabled:!sheetId});
  const printCommand = (fields: Omit<SourceCommand<'sheet.setPrintSettings'>, 'kind' | 'sheetId'>) => command('setPrintSettings', fields);
  const changeView = (fields: Omit<SourceCommand<'sheet.setViewState'>, 'kind' | 'sheetId' | 'workbookViewId'>) => sheetId ? command('setViewState', { workbookViewId: numeric(viewState.workbookViewId), ...fields }) : undefined;
  const autoFit = (axis: SheetAxis, caption: Caption, icon: string) => ({
    label: tools.label(caption), icon, disabled: !target,
    run: () => {
      const selection = selected();
      if (!selection) return;
      const [start, end] = selection.range.split(':').map(sheetAddress);
      if (start) dispatch(sheetAxisFit(selection.sheet, axis, start[axis], (end ?? start)[axis]));
    },
  });
  const visibility = (caption: Caption, axis: SheetAxis, hidden: boolean) => ({
    label: tools.label(caption),
    icon: hidden ? 'eye-off' : 'eye',
    disabled: !target,
    run: () => tools.app.act(async () => {
      const selection = selected();
      if (!selection) return;
      const [first, last] = selection.range.split(':').map(sheetAddress);
      if (!first) return;
      await tools.dispatch(sheetAxisVisibility(selection.sheet, axis, first[axis], (last ?? first)[axis], hidden));
    }),
  });
  const paneOption = (caption: Caption, anchor?: [row: number, column: number]) => ({
    label: tools.label(caption),
    disabled: !target,
    run: () => {
      const selection = selected();
      if (!selection) return;
      cancelHeaderFreeze(formulaTools.drawingGrid());
      const [row, column] = anchor ?? [selection.row, selection.column];
      const activeView = object(sheets.find(entry => entry.id === selection.sheet)?.view);
      dispatch({kind:'sheet.setViewState', sheetId: selection.sheet, workbookViewId: numeric(activeView.workbookViewId),
        pane: row > 1 || column > 1 ? {
          state: 'frozen', xSplit: column - 1, ySplit: row - 1, topLeftCell: sheetColumn(column) + row,
          activePane: row > 1 && column > 1 ? 'bottomRight' : row > 1 ? 'bottomLeft' : 'topRight',
        } : null });
    },
  });
  const pane = object(viewState.pane);
  // The ribbon can still describe the previous cell until the next frame.
  // Resolve both captions and commands from the same selection on open.
  const freezeOptions = () => {
    const activeCell=selected();
    const row=activeCell?.row??1,column=activeCell?.column??1;
    const tableHeader=records(sheet.tables).map(item=>sheetRange(stringValue(item.range)))
      .find(b=>b&&b.start.row<=row&&b.end.row>=row&&b.start.column<=column&&b.end.column>=column);
    const filter=sheetRange(stringValue(object(sheet.autoFilter).reference));
    const inFilter=filter && filter.start.row<=row && filter.end.row>=row &&
      filter.start.column<=column && filter.end.column>=column;
    const header=tableHeader?.start.row??(inFilter?filter.start.row:1);
    const frozen = pane.state === 'frozen' || pane.state === 'frozenSplit';
    const previousColumn = column > 1 ? sheetColumn(column - 1) : '';
    const option = (caption: Caption, r: number, c: number) => {
      const selected = frozen && (numeric(pane.xSplit) || 0) === c - 1 && (numeric(pane.ySplit) || 0) === r - 1;
      return { ...paneOption(caption, [r, c]), ...(selected && {checked:true}) };
    };
    const firstColumn = option(['冻结首列','Freeze first column'], 1, 2);
    const headerCommand = option(['冻结表头','Freeze header'], header+1, 1);
    const tableHead={...headerCommand,run:()=>{
      const grid=formulaTools.drawingGrid(),active=selected();
      if(!grid||!active||active.sheet!==sheetId)return;
      queueHeaderFreeze(grid,tools.app.language.startsWith('zh'),()=>{
        const current=selected();
        return current?.sheet===active.sheet && current.cell===active.cell && current.range===active.range &&
          grid===formulaTools.drawingGrid() && !grid.classList.contains('worksheet-editing');
      },headerCommand.run);
    }};
    return {firstColumn,tableHead,items:[
      ...(frozen ? [paneOption(['取消冻结窗格','Unfreeze panes'], [1, 1])] : []),
      ...(row>1&&column>1 ? [paneOption(['冻结至第'+(row-1)+'行'+previousColumn+'列','Freeze through row '+(row-1)+' and column '+previousColumn])] : []),
      ...(row > 1 ? [option(['冻结至第' + (row - 1) + '行', 'Freeze through row ' + (row - 1)], row, 1)] : []),
      ...(column > 1 ? [option(['冻结至' + previousColumn + '列', 'Freeze through column ' + previousColumn], 1, column)] : []),
      tableHead, option(['冻结首行','Freeze top row'],2,1), firstColumn,
    ]};
  };
  const freeze = (home=false) => tools.menu(['冻结窗格','Freeze panes'],'panels-top-left',
    ()=>freezeOptions().items, false, 'position', home ? {
      alias:['冻结','Freeze'],
      shortcuts:[freezeOptions().firstColumn,{label:tools.label(['冻结表头','Freeze header']),run:()=>freezeOptions().tableHead.run()}],
    } : {});
  const split = tools.action(pane.state==='split'?['取消拆分','Remove split']:['拆分窗口', 'Split window'], 'panels-top-left', () => {
    cancelHeaderFreeze(formulaTools.drawingGrid());
    const selection = selected();
    if (!selection) return;
    const source = sheets.find(entry => entry.id === selection.sheet);
    const activeView = object(source?.view);
    const existing = object(activeView.pane);
    const screen = worksheetScreen(readSheetLayout(source?.layout), readGridTypeface(source?.gridTypeface),
      navigator.platform.startsWith('Mac'));
    const { row, column } = selection.row === 1 && selection.column === 1
      ? { row: 2, column: 2 } : selection;
    dispatch({kind:'sheet.setViewState', sheetId: selection.sheet, workbookViewId: numeric(activeView.workbookViewId),
      pane: existing.state === 'split' ? null : { state: 'split',
        ...worksheetSplitAt(screen,row,column,!!activeView.showFormulas), topLeftCell: sheetColumn(column) + row,
        activePane: row > 1 && column > 1 ? 'bottomRight' : row > 1 ? 'bottomLeft' : 'topRight' },
    });
  }, { disabled: !target, pressed: pane.state === 'split' });
  const chartSource = escaped + range;
  const quickChart=(type:string,caption:Caption,glyph:string,full=false)=>{
    const disabled=!target||sheetProtected||last.column-first.column>254;
    const open=(anchorNode:HTMLElement,variant?:string)=>{
      const target=selected();
      if (!target) return;
      tools.app.act(async()=>{
        const inferred=target.range.includes(':')?{}:await view.sheetData('selection-region',
          {sheet:target.sheet,ranges:[target.range],cell:target.cell});
        const region=(!target.range.includes(':')&&tableArea)||stringValue(inferred.expanded??inferred.range)||target.range;
        if(selected()?.cell!==target.cell||selected()?.sheet!==target.sheet)return;
        openQuickChart(tools.app,anchorNode,{...target,range:region},sheetName,type,chartTypes.map(([value,text])=>[value,tools.label(text)]),
          query=>view.sheetData('grid',query),settings=>tools.dispatch(command('addChart',settings)),object(palette.theme),variant,full);
      });
    };
    const main=tools.action(caption,glyph,a=>open(a),{disabled});
    if(full)return main;
    const more=tools.action([caption[0]+'图库',caption[1]+' gallery'],'chevron-down',a=>{
      quickChartGallery(tools.app,a,type,object(palette.theme),variant=>open(a,variant));
    },{disabled,compact:true});
    more.setAttribute('aria-haspopup','dialog');
    return splitTool(main,more);
  };
  const canRefreshCharts = !sheetProtected && records(sheet.drawings).some(item => {
    const chart = object(item.chart);
    return chart.format === 'classic' && !chart.pivotSource;
  });
  const anchor = { kind: 'oneCell' as const, from: { row: first.row, column: first.column, rowOffset: 0, columnOffset: 0 }, width: 300, height: 180 };
  const pivotAnchor = !pivot ? anchor : { ...anchor, from: { ...anchor.from, row: pivot.start.row,
    column: Math.min(16_384, pivot.end.column + 2) } };
  const pivotChart = (context=false) => !inPivot ? launchTool('pivotChart',['透视图','PivotChart'],'chart-column') :
    tools.form(context?['数据透视图','PivotChart']:['透视图', 'PivotChart'], 'chart-column', [
      field('type', ['图表类型', 'Chart type'], 'bar', 'text', chartTypes.filter(([id]) => id !== 'scatter')),
      field('title', ['标题', 'Title'], tools.label(['透视图', 'PivotChart'])),
      field('at',['放置位置','Place at'],sheetColumn(pivotAnchor.from.column)+pivotAnchor.from.row),
    ], !sheetProtected ? values => {
      const at=sheetAddress(values.at??'');if(!at)throw new Error(tools.label(['请输入有效的目标首格','Enter a valid destination cell']));
      return command('createPivotChart', {cell,name:values.title||'PivotChart',title:values.title,
        chartType:values.type,anchor:{...pivotAnchor,from:{...pivotAnchor.from,...at}}});
    } : undefined);
  const drawingForm = (caption: Caption, icon: string, kind: 'addShape'|'addTextBox'|'addWordArt', width: number, height: number, fields: OfficeField[]) =>
    tools.action(caption,icon,control => {
      const selection = selected();
      if (!selection) return;
      const placementFields = [field('at',['放置位置','Place at'],selection.cell),
        field('width',['宽度（像素）','Width (px)'],String(width),'number'),
        field('height',['高度（像素）','Height (px)'],String(height),'number')];
      tools.app.form(control.getBoundingClientRect(),[...fields,...placementFields].map(({ options, ...item }) => ({ ...item,label:tools.label(item.label),
        ...(options && { options: options.map(([value, caption]) => ({ value, label: tools.label(caption) })) }),
      })),({at,width,height,...values}) => {
        const from=sheetAddress((at??'').trim().toUpperCase());
        if(!from||!(Number(width)>0&&Number(height)>0))throw new Error(tools.label(['请检查放置位置与尺寸。','Check location and size.']));
        return tools.dispatch(command(kind,{...values,name:values.name??'',sheetId:selection.sheet,
          anchor:{kind:'oneCell',from,width:Number(width),height:Number(height)}}));
      });
    },{disabled:!sheetId || sheetProtected});

  const [family,size,...decorations]=sheetFontControls(tools,style,styleCommand,palette,target?.mixedStyles,()=>[
    ...borderDrawingMenu(tools,sheetId,formulaTools.drawingGrid,sheetProtected,palette.theme),
    {label:tools.label(['插入斜线表头','Insert diagonal header']),run:()=>diagonalHeader.run()},
    {label:tools.label(['其他边框…','More borders…']),run:()=>{const item=selected();if(item)editCellFormat(view.pageTools,item,'border')}},
  ]);
  family.classList.add('office-font-family');
  size.classList.add('office-font-size');
  const horizontalAlignment = ([...alignments,['distributed',['分散对齐','Distributed'],'align-horizontal-space-between']] as const).map(([id,caption,icon])=>{
    const mode=style.horizontalMode??style.textAlign;
    const control = sheetStyleButton(tools,caption,icon,styleCommand,{alignment:{horizontal:id,
      ...(id==='justify'?{wrapText:true,indent:0}:id==='center'?{indent:0}:{})}},{compact:true,pressed:mode===id});
    if (mixedStyle('alignment')) control.setAttribute('aria-pressed','mixed');
    return control;
  });
  const wrapped = style.whiteSpace==='pre-wrap' && !mixedStyle('wrap');
  function numberSelector(){
    const value=stringValue(style.numberFormat)||'General';
    const mixed=mixedStyle('numberFormat');
    const options:OfficeOption[]=numberFormats.map(([code,caption])=>[code,caption]);
    options.push(['0',['整数','Integer']],['#,##0.00',['千位分隔','Thousands']],['yyyy-mm-dd',['日期','Date']]);
    if(!options.some(([code])=>code===value)){
      const caption:Caption=value.startsWith('_(')?['会计专用','Accounting']:value.includes('%')?['百分比','Percentage']:
        /[¥$€£₩]/u.test(value)?['货币','Currency']:/^[0#,]+(\.0+)?$/u.test(value)?['数值','Number']:['自定义','Custom'];
      options.unshift([value,caption]);
    }
    const choose=(code:string)=>{
      const active=selected();
      if(!active)return;
      if(code==='more'){
        select.value=mixed?'':value;
        editCellFormat(select,active,'number');
      }else if(code!==(stringValue(active.style?.numberFormat)||'General')||active.mixedStyles?.includes('numberFormat')){
        dispatch(styleCommand({numberFormat:code}));
      }
    };
    const select=sheetStyleSelect(tools,['数字格式','Number format'],value,[...options,['more',['其他数字格式…','More number formats…']]],mixed,
      styleCommand({})?choose:undefined);
    const open=()=>{
      const active=selected();
      if(!active||select.disabled)return;
      const panel=element('div','menu sheet-numeric-options');
      panel.setAttribute('role','listbox');
      panel.setAttribute('aria-label',tools.label(['数字格式','Number format']));
      const buttons=numberFormats.map(([code,caption,glyph])=>{
        const item=button(tools.label(caption),()=>{
          tools.app.popups.close(true);
          choose(code);
        },glyph,'flat-button');
        item.setAttribute('role','option');
        item.setAttribute('aria-selected',String(!mixed&&code===value));
        item.dataset.numberFormat=code;
        const sample=element('small');
        if(code==='General')sample.textContent=tools.label(['无特定格式','No specific format']);
        item.append(element('span','',tools.label(caption)),sample);panel.append(item);
        return {sample,code,item};
      });
      const more=button(tools.label(['其他数字格式…','More number formats…']),()=>{
        tools.app.popups.close(true);choose('more');
      },'sliders-horizontal','flat-button');
      more.append(element('span','',tools.label(['其他数字格式…','More number formats…'])));panel.append(more);
      const controls=[...buttons.map(entry=>entry.item),more];
      panel.addEventListener('keydown',event=>{
        const index=controls.findIndex(item=>item===document.activeElement);
        const next=event.key==='ArrowUp'?Math.max(0,index-1):event.key==='ArrowDown'?Math.min(controls.length-1,index+1):
          event.key==='Home'?0:event.key==='End'?controls.length-1:undefined;
        if(next===undefined)return;
        event.preventDefault();event.stopPropagation();
        controls[next]?.focus();controls[next]?.scrollIntoView({block:'nearest'});
      });
      select.focus({preventScroll:true});
      tools.app.popups.open(select.getBoundingClientRect(),panel,true,false,'bottom');
      (buttons.find(b=>b.item.ariaSelected==='true')??itemAt(buttons, 0)).item.focus({preventScroll:true});
      tools.app.act(async()=>{
        for(const {sample,code} of buttons){
          if(!panel.isConnected)break;
          if(code==='General')continue;
          const result=await formulaTools.read({view:'number-format',sheet:active.sheet,cell:active.cell,code});
          sample.textContent=stringValue(result.text)||stringValue(active.value)||'—';
        }
      });
    };
    select.addEventListener('pointerdown',event=>{
      if(event.button!==0||select.disabled)return;
      event.preventDefault();open();
    });
    select.addEventListener('keydown',event=>{
      if(!['Enter',' '].includes(event.key)&&!(event.altKey&&event.key==='ArrowDown'))return;
      event.preventDefault();event.stopPropagation();open();
    });
    return select;
  }
  const wrap = sheetStyleButton(tools,['自动换行','Wrap text'],'wrap-text',styleCommand,{alignment:{wrapText:!wrapped}},{pressed:wrapped});
  if (mixedStyle('wrap')) wrap.setAttribute('aria-pressed','mixed');
  const typography = tools.menu(['更多字体格式', 'More font formatting'], 'type', [
    tools.item(['删除线', 'Strikethrough'], styleCommand({ font: { strike: !stringValue(style.textDecoration).includes('line-through') } }), 'strikethrough'),
    tools.item(['上标', 'Superscript'], styleCommand({ font: { verticalAlignment: style.fontVerticalAlign === 'superscript' ? 'baseline' : 'superscript' } })),
    tools.item(['下标', 'Subscript'], styleCommand({ font: { verticalAlignment: style.fontVerticalAlign === 'subscript' ? 'baseline' : 'subscript' } })),
    tools.item(['基线', 'Baseline'], styleCommand({ font: { verticalAlignment: 'baseline' } })),
    tools.item(['双下划线', 'Double underline'], styleCommand({ font: { underline: 'double' } }), 'underline'),
  ], true, 'position');
  const vertical = [
    ['top', ['顶部对齐', 'Align top']], ['center', ['垂直居中', 'Align middle']], ['bottom', ['底部对齐', 'Align bottom']],
  ] as const;
  const verticalAlignment=vertical.map(([id,caption],i)=>{
    const b=sheetStyleButton(tools,caption,itemAt(['align-start-vertical','align-center-vertical','align-end-vertical'], i),styleCommand,{alignment:{vertical:id}},
      {compact:true,pressed:(style.verticalAlign??'bottom')===(id==='center'?'middle':id)});
    if(mixedStyle('verticalAlign'))b.setAttribute('aria-pressed','mixed');
    return b;
  });
  const indent=(delta:number)=>{
    const level=numeric(style.indent)||0;
    const next=Math.max(0,Math.min(250,level+delta));
    return tools.action(delta<0?['减少缩进','Decrease indent']:['增加缩进','Increase indent'],
      delta<0?'indent-decrease':'indent-increase',()=>{
        const current=selected()?.style;
        const value=Math.max(0,Math.min(250,(numeric(current?.indent)||0)+delta));
        const mode=stringValue(current?.horizontalMode??current?.textAlign);
        const horizontal=mode==='right'||mode==='distributed'?mode:'left';
        dispatch(styleCommand({alignment:{indent:value,horizontal}}));
      },{compact:true,disabled:!styleCommand({})||next===level&&!mixedStyle('indent')});
  };
  const styleOptions = namedStyles.filter(item => !item.hidden).map(item => {
    const name = stringValue(item.name);
    const keepFill=item.builtinId===15||item.builtinId===25;
    return {value:name,label:name,paint:{...(!keepFill&&{backgroundColor:'',backgroundImage:''}),...object(item.preview)}};
  });
  const activeThread=records(object(sheet.review).conversations).find(entry=>entry.reference===cell);
  const rootMessage=records(activeThread?.messages)[0];
  const allNotes=records(object(sheet.review).classicComments);
  const canAnnotate=Boolean(sheetId)&&!allNotes.some(n=>n.ref===cell&&n.readOnly)&&!(sheetProtected&&sheetProtection.objects===true);
  const notes=allNotes.filter(note=>!note.readOnly);
  const currentNote=notes.find(note=>note.ref===cell);
  const currentBox=currentNote??(activeThread?.noteLayout?object(activeThread.noteLayout):undefined);
  const canLayout=canAnnotate&&!object(sheet.review).layoutReadOnly;
  // Project actual presentation records, including boxes attached to threads.
  // Never synthesize a reply or replace a comment to change its visibility.
  const boxes=sheets.flatMap(page=>{
    const review=object(page.review);
    if(review.layoutReadOnly)return [];
    const protection=object(review.protection);
    const locked=protection.sheet===true&&protection.objects===true;
    return [...records(review.classicComments).filter(note=>!note.readOnly),
      ...records(review.conversations).flatMap(t=>t.noteLayout?[object(t.noteLayout)]:[])]
      .map(note=>({sheetId:stringValue(page.id),cell:stringValue(note.ref),...optionalField('noteId',typeof note.id==='string'?note.id:undefined),visible:!!note.visible,locked}));
  });
  const allVisible=!!boxes.length&&boxes.every(box=>box.visible);
  const layoutBatch=(reset:boolean):SpreadsheetEdit|undefined=>{
    const items=reset?boxes:boxes.filter(box=>box.visible===allVisible);
    if(!items.length||items.some(box=>box.locked))return;
    return {kind:'document.batch',commands:items.map(({sheetId,cell,noteId})=>({
      kind:'sheet.setCommentLayout',sheetId,cell,...optionalField('noteId',noteId),...(reset?{reset:true}:{visible:!allVisible}),
    }))};
  };
  // Selection updates before the ribbon's next paint. A click on a stale
  // button must never delete the previous cell's discussion.
  const deleteAnnotation=()=>{
    const control=tools.action(['删除批注','Delete comment'],'trash-2',()=>{
      const current=selected();
      if (!current || current.sheet!==sheetId || current.cell!==cell) return;
      const edit=rootMessage?command('deleteThreadedComment',{commentId:stringValue(rootMessage.id),deleteReplies:true}):
        currentNote?command('deleteComment',{cell,noteId:stringValue(currentNote.id)}):undefined;
      if(canAnnotate&&edit)tools.app.act(()=>tools.dispatch(edit));
    },{disabled:!canAnnotate||!rootMessage&&!currentNote});
    control.dataset.annotationCell=cell;
    return control;
  };
  const lockCell=()=>{
    const control=tools.command(['锁定单元格','Lock cells'],'lock',styleCommand({protection:{locked:style.locked===false||mixedStyle('locked')}}),
      {compact:true,pressed:style.locked!==false});
    if(mixedStyle('locked'))control.setAttribute('aria-pressed','mixed');
    return control;
  };
  const printSettings = object(sheet.printSettings);
  const printOptions = object(printSettings.options);
  const pageSetup = object(printSettings.pageSetup);
  const pageMargins = object(printSettings.margins);
  const breakAt = (axis: 'row' | 'column', remove = false) => {
    const key = axis === 'row' ? 'rowBreaks' : 'columnBreaks';
    const selection=selected();
    const boundary=selection?.sheet===sheetId&&sheetRange(selection?.range??'')?.start;
    if(!boundary)return;
    const id = axis === 'row' ? boundary.row - 1 : boundary.column - 1;
    if(id<1)return;
    const previous = records(object(printSettings[key]).breaks).map(item => ({ id: numeric(item.position),
      min: numeric(item.min), max: numeric(item.max), manual: item.manual === true, pivotCreated: item.pivotCreated === true }));
    if (remove && !previous.some(item => item.id === id && item.manual === true)) return undefined;
    const replacement = previous.filter(item => item.id !== id);
    if (!remove) replacement.push({ id, min: 0, max: axis === 'row' ? 16_383 : 1_048_575, manual: true, pivotCreated: false });
    return printCommand({ [key]: replacement });
  };
  const printName = (name: 'Print_Titles' | 'Print_Area', formula?: string):SingleEdit => {
    const named={scopeSheetId:sheetId,name:'_xlnm.'+name};
    return formula?{kind:'workbook.upsertDefinedName',...named,formula}:{kind:'workbook.deleteDefinedName',...named};
  };
  const printScale = (fitToPage: boolean, setup: NonNullable<SourceCommand<'sheet.setPrintSettings'>['pageSetup']>): SpreadsheetEdit => ({ kind: 'document.batch', commands: [
    command('setProperties', { fitToPage }), printCommand({ pageSetup: setup }),
  ] });
  const pageChoice=(caption:Caption,edit:SpreadsheetEdit|undefined,checked:boolean)=>({...tools.item(caption,edit),checked});
  const openSetup=(caption:Caption,page=0)=>({label:tools.label(caption),run:()=>showPage(page)});
  const paperId=Number(pageSetup.paperSize??9);
  const loadedSize=sheetPaperDimensions({paperSize:paperId,paperWidth:pageSetup.paperWidth,paperHeight:pageSetup.paperHeight,
    orientation:stringValue(pageSetup.orientation)});
  const loadedPaper=worksheetPaperSizes.some(([id])=>id===paperId);
  const previous=previousMargins();
  const marginOption=(caption:Caption,values?:NonNullable<ReturnType<typeof previousMargins>>)=>({
    label:tools.label(caption),disabled:!values||!sheetId,
    checked:!!values&&tableKeys(values).every(k=>Math.abs(Number(pageMargins[k])-Number(values[k]))<1e-7),
    leadingSample:()=> {
      const paper=element('span','worksheet-margin-icon');
      if(values) paper.style.padding=(['top','right','bottom','left'] as const).map(k=>Math.round(Number(values[k])*5)+'px').join(' ');
      paper.append(element('span'));
      return paper;
    },
    sample:()=>{
      const grid=element('span','worksheet-margin-values');
      const captions:Caption[]=[['上','Top'],['下','Bottom'],['左','Left'],['右','Right'],['页眉','Header'],['页脚','Footer']];
      if(values)(['top','bottom','left','right','header','footer'] as const).forEach((side,i)=>{
        grid.append(element('span','',tools.label(itemAt(captions, i))+' '+(Number(values[side])*2.54).toFixed(2)));
      });
      return grid;
    },
    run:()=>{if(values)tools.app.act(()=>tools.dispatch(printCommand({pageMargins:values})))},
  });
  const margins=(tb:number,lr:number,hf:number)=>({top:tb,bottom:tb,left:lr,right:lr,header:hf,footer:hf});
  const fitChoice=(caption:Caption,w:number,h:number)=>pageChoice(caption,
    printScale(true,{fitToWidth:w,fitToHeight:h,scale:null}),
    !!sheet.fitToPage&&Number(pageSetup.fitToWidth??1)===w&&Number(pageSetup.fitToHeight??1)===h);
  const areas=(target?.ranges?.length?target.ranges:[range]).map(ref=>escaped+ref.split(':').map(abs).join(':'));
  const existingAreas=stringValue(sheet.printArea).split(/,(?=(?:[^']*'[^']*')*[^']*$)/u).filter(Boolean);
  const additional=areas.filter(term=>!existingAreas.some(a=>a.slice(a.lastIndexOf('!')+1)===term.slice(term.lastIndexOf('!')+1)));
  const combinedBreak=(remove:boolean)=>{
    const row = breakAt('row', remove);
    const column = breakAt('column', remove);
    return row && column ? { ...row, ...column } : row ?? column;
  };
  const scaleButton=tools.action(['打印缩放','Print scale'],'scaling',anchor=>{
    const toolbar=element('form','worksheet-scale');
    const caption=tools.label(['打印比例 (%)','Print scale (%)']);
    const percent=input(caption,String(pageSetup.scale??100),'number');
    percent.min='10';percent.max='400';percent.step='1';percent.required=true;
    const submit=element('button','',tools.label(['应用','Apply']));
    toolbar.append(element('label','',caption),percent,submit);
    toolbar.onsubmit=event=>{
      event.preventDefault();
      if(!percent.reportValidity())return;
      tools.app.popups.close();
      tools.app.act(()=>tools.dispatch(printScale(false,{scale:percent.valueAsNumber})));
    };
    tools.app.popups.menu(anchor.getBoundingClientRect(),[
          pageChoice(['无缩放','No scaling'],printScale(false,{scale:100,fitToWidth:null,fitToHeight:null}),!sheet.fitToPage&&Number(pageSetup.scale??100)===100),
          fitChoice(['将工作表调整为一页','Fit sheet on one page'],1,1),
          fitChoice(['将所有列调整为一页','Fit all columns on one page'],1,0),
          fitChoice(['将所有行调整为一页','Fit all rows on one page'],0,1),
          openSetup(['自定义缩放…','Custom scaling…']),
    ],{toolbar});
  });
  scaleButton.setAttribute('aria-haspopup','menu');
  scaleButton.append(icon('chevron-down'));
  const manualBreaks=['rowBreaks','columnBreaks'].some(key=>records(object(printSettings[key]).breaks).some(entry=>entry.manual));
  function customColors():void{
    tools.app.form(themes.getBoundingClientRect(),[
      {id:'scheme',label:tools.label(['颜色方案名称','Color scheme name']),value:stringValue(theme.name)||'Office'},
      ...itemAt(themePalettes, 0).accent.map((rgb,index)=>{
        const id='accent'+(index+1);
        return {id,label:tools.label(['强调色 '+(index+1),'Accent '+(index+1)]),type:'color',
          value:solidColor(object(theme.colors)[id])||'#'+rgb};
      }),
    ],({scheme,...colors})=>tools.dispatch({kind:'workbook.setThemeColors',...optionalField('name',scheme),colors}));
  }
  const fontScheme = {
    label: tools.label(['主题字体', 'Theme fonts']),
    run: () => {},
    children: themeFonts.map(fonts => tools.item([fonts.name+' · '+fonts.eastAsian, fonts.name],
      {kind:'workbook.setThemeColors', fonts})),
  };
  const themes=tools.menu(['主题','Themes'],'palette',[
    {label:tools.label(['主题样式','Theme styles']),run:()=>{},children:themePalettes.map((p,i)=>tools.item(p.name,{
      kind:'workbook.setThemeColors',themeName:p.name[1],name:p.name[1],...optionalField('fonts',themeFonts[i]),...optionalField('effect',themeEffects[i]),
      colors:Object.fromEntries(p.accent.map((rgb,j)=>['accent'+(j+1),rgb])),
    }))},
    {label:tools.label(['配色主题','Color themes']),run:()=>{},children:[
      ...themePalettes.map(palette=>tools.item(palette.name,{
        kind:'workbook.setThemeColors',name:palette.name[1],colors:Object.fromEntries(palette.accent.map((rgb,i)=>['accent'+(i+1),rgb])),
      })),
      {label:tools.label(['自定义主题颜色','Custom theme colors']),run:customColors},
    ]},
    fontScheme,
    {label:tools.label(['主题效果','Theme effects']),run:()=>{},children:themeEffects.map((effect,i)=>
      tools.item([itemAt(['无阴影','柔和','深色阴影'], i),effect],{kind:'workbook.setThemeColors',effect}))},
  ], false, 'element', { shortcuts: [{ ...fontScheme, preferredFor: ['字体', 'Fonts'] }] });
  const selectionMerges = (selection: SheetSelection | undefined) => {
    if (!selection) return [];
    const ranges = (selection.ranges ?? [selection.range]).map(sheetRange);
    const worksheet = sheets.find(entry => entry.id === selection.sheet);
    return records(worksheet?.merges).filter(merge => ranges.some(range => range && intersectsSheetMerge({
      startRow: numeric(merge.startRow), startColumn: numeric(merge.startColumn),
      endRow: numeric(merge.endRow), endColumn: numeric(merge.endColumn),
    }, range.start.row, range.start.column, range.end.row, range.end.column)));
  };
  const canMerge = (selection: SheetSelection | undefined) => selection?.range.includes(':')
    && (selection.ranges?.length ?? 1) === 1 && !selectionMerges(selection).length;
  const merged=selectionMerges(target);
  const mergeControl=tools.action(['合并单元格','Merge cells'],'merge',anchor=>{
    const item=selected();
    if(!item)return;
    if(selectionMerges(item).length){unmerge(true);return}
    if(canMerge(item))tools.app.act(()=>view.sheetMerge(anchor,item,'center'));
  },{disabled:!canMerge(target)&&!merged.length,pressed:!!merged.length});
  mergeControl.dataset.hint=tools.label(merged.length?['取消合并','Unmerge cells']:['合并居中','Merge and center']);
  const mergeArea=sheetRange(range);
  const blockedTable=records(sheet.tables).find(entry=>{
    const b=sheetRange(stringValue(entry.range));
    return mergeArea && b && b.start.row<=mergeArea.end.row && b.end.row>=mergeArea.start.row &&
      b.start.column<=mergeArea.end.column && b.end.column>=mergeArea.start.column;
  });
  const mergeArrow=tools.action(['合并选项','Merge options'],'chevron-down',anchor=>{
    const selection=selected();
    if(!selection)return;
    const position=anchor.getBoundingClientRect();
    const bounds=sheetRange(selection.range);
    const single=bounds&&bounds.start.column===bounds.end.column;
    const parts=selectionMerges(selection);
    const item=(variant:'center'|'all'|'equal'|'rows'|'join',caption:Caption)=>({
      label:tools.label(caption),disabled:!canMerge(selection),
      run:()=>tools.app.act(()=>view.sheetMerge(anchor,selection,variant)),
    });
    tools.app.popups.menu(position,[
      ...(parts.length?[{label:tools.label(['取消合并','Unmerge cells']),run:()=>unmerge()}]:[
        item('center',['合并居中','Merge and center']),item('all',['合并单元格','Merge cells']),
        ...(single?[item('equal',['合并相同单元格','Merge equal cells'])]:[]),
        item('join',['合并内容','Merge contents']),
        ...(!single?[
          item('rows',['按行合并','Merge across rows']),
          {...tools.item(['跨列居中','Center across selection'],styleCommand({alignment:{horizontal:'centerContinuous'}})),separated:true},
        ]:[]),
      ]),
      {label:tools.label(['设置默认合并方式…','Default merge actions…']),separated:true,run:()=>mergeSettings(tools.app)},
    ]);
  },{disabled:!target||!canMerge(target)&&!selectionMerges(target).length,compact:true});
  if(blockedTable)for(const control of [mergeArrow,mergeControl]){
    control.setAttribute('disabled','');
    control.title=control.dataset.hint=tools.label(['不能合并表格内的单元格 · ','Cannot merge cells in a table · '])+stringValue(blockedTable.name);
  }
  const unmerge=(interactive=false)=>{
    const selection=selected();
    if(!selection)return;
    const sheetId=selection.sheet;
    const commands:EditOf<'sheet.unmergeCells'>[]=selectionMerges(selection).map(merge=>command('unmergeCells',{
      sheetId,range:stringValue(merge.reference)||sheetColumn(numeric(merge.startColumn))+numeric(merge.startRow)
        +':'+sheetColumn(numeric(merge.endColumn))+numeric(merge.endRow),
    }));
    if(!commands.length)return;
    const bounds=commands.length===1?sheetRange(stringValue(commands[0]?.range)):undefined;
    const apply=(fill:boolean)=>{
      const current=selected();
      if(current?.sheet!==sheetId||selection.range!==current.range)return;
      const edits:SingleEdit[]=[...commands];
      if(fill&&bounds){
        const {start,end}=bounds;
        const col=sheetColumn(start.column);
        const size=end.row-start.row+1;
        for(let count=1;count<size;count*=2){
          const first=col+start.row;
          const rows=Math.min(size-count,count);
          edits.push({kind:'sheet.copyRange',sourceSheetId:sheetId,destinationSheetId:sheetId,paste:'formulas',
            range:rows===1?first:first+':'+col+(start.row+rows-1),destinationCell:col+(start.row+count)});
        }
      }
      dispatch(edits.length>1?{kind:'document.batch',commands:edits}:edits[0]);
    };
    if(interactive&&bounds&&bounds.start.column===bounds.end.column&&selection.value){
      const pref=mergePreference(tools.app,'split');
      if(pref==='ask'){
        askMerge(tools.app,'split',stringValue(commands[0]?.range)+' · '+tools.label(['拆分合并单元格','Unmerge cells']),
          tools.label(['常规拆分','Unmerge']),tools.label(['拆分并填充内容','Unmerge and fill']),apply);
        return;
      }
      apply(pref==='fill');return;
    }
    apply(false);
  };
  const tables = records(sheet.tables);
  const table = tables.find(entry => {
    const bounds = sheetRange(stringValue(entry.range));
    return bounds && target && target.row >= bounds.start.row && target.row <= bounds.end.row
      && target.column >= bounds.start.column && target.column <= bounds.end.column;
  });
  const tableBounds = table && sheetRange(stringValue(table.range));
  const tableColumn = tableBounds && target ? target.column - tableBounds.start.column : 0;
  const tableColumnInfo = table && records(table.columns)[tableColumn];
  const tableCommand = (action: string, properties: Omit<EditOf<'sheet.manageStructuredTable'>,'action'|'kind'|'sheetId'> = {}) => command('manageStructuredTable',
    { action, ...(table ? { tableId: stringValue(table.id) } : {}), ...properties });
  const tableColors=['#156082','#e97132','#196b24','#0f9ed5','#a02b93','#4ea72e']
    .map((fallback,i)=>solidColor(object(theme.colors)['accent'+(i+1)])||fallback);
  const activeTable=()=>{
    const selection=selected();
    if(!selection)return;
    const active=sheets.find(s=>s.id===selection.sheet);
    return records(active?.tables).find(item=>{
      const area=sheetRange(stringValue(item.range));
      return area&&selection.row>=area.start.row&&selection.row<=area.end.row&&
        selection.column>=area.start.column&&selection.column<=area.end.column;
    });
  };
  const makeTable=async(anchor:HTMLElement,styleName?:string)=>{
    const selection=selected();
    if(!selection)return;
    const position=anchor.getBoundingClientRect();
    const source=selection.range.includes(':')?selection.range:
      stringValue((await view.sheetData('selection-region',{sheet:selection.sheet,ranges:[selection.range],cell:selection.cell})).range)||selection.range;
    if(selected()?.range!==selection.range||selected()?.sheet!==selection.sheet)return;
    const allNames=new Set(sheets.flatMap(item=>records(item.tables).map(t=>stringValue(t.name).toLowerCase())));
    let i=1;
    while(allNames.has('table'+i))i++;
    const box=sheetRange(source);
    if(!box)return;
    const {start,end}=box;
    const sample=await view.sheetData('grid',{sheet:selection.sheet,rowStart:start.row,rowCount:1,
      columnStart:start.column,columnCount:Math.min(128,end.column-start.column+1)});
    if(selected()?.range!==selection.range||selected()?.sheet!==selection.sheet)return;
    const fields=records(records(sample.rows)[0]?.cells);
    const hasHeaders=fields.length>0&&fields.every(c=>stringValue(c.value).trim().length>0&&c.textKind!=='number'&&
      typeof c.rawValue!=='number'&&!c.formula&&Number.isNaN(Number(c.value)));
    const absolute=(p:typeof start)=>'$'+sheetColumn(p.column)+'$'+p.row;
    tools.app.form(position,[
      {id:'range',label:tools.label(['区域','Range']),value:'='+absolute(start)+':'+absolute(end)},
      {id:'header',label:tools.label(['首行是表头','First row has headers']),type:'checkbox',value:hasHeaders?'yes':'no'},
      {id:'filter',label:tools.label(['筛选按钮','Filter button']),type:'checkbox',value:'yes'},
      {id:'name',label:tools.label(['表名','Table name']),value:'Table'+i},
      {id:'columns',label:tools.label(['自定义列名（逗号分隔）','Custom column names (comma-separated)'])},
    ],values=>{
      const columns=values.columns?.trim()?values.columns.split(/[,，]/u).map(c=>c.trim()):undefined;
      const range=values.range?.replace(/^=/u,'').replaceAll('$','').toUpperCase()??'';
      const filter=values.filter==='yes',header=values.header==='yes';
      const properties={range,...optionalField('name',values.name?.trim()),header,filter,...(styleName?{styleName}:{}),...(columns?{columns}:{})};
      if(header||!filter)return tools.dispatch(tableCommand('create',properties));
      const region=sheetRange(range);
      if(!region||region.sheet||region.end.row>=sheetLimits.rows)
        throw Error(tools.label(['请选择可向下增加标题行的本表区域。','Select a local range with room for a header row.']));
      const left=sheetColumn(region.start.column),right=sheetColumn(region.end.column);
      const first=left+region.start.row+':'+right;
      const names=columns??Array.from({length:region.end.column-region.start.column+1},(_,index)=>tools.label(['列','Column'])+(index+1));
      // Shift through the existing reference-aware edit before adding filters.
      // Both steps share one revision and one undo entry.
      return tools.dispatch({kind:'document.batch',commands:[
        command('insertCells',{range:first+region.start.row,direction:'down'}),
        tableCommand('create',{...properties,header:true,columns:names,range:first+(region.end.row+1)}),
      ]});
    },undefined,form=>{
      const inputs=Array.from(form.querySelectorAll('input'));
      const extra=element('details');
      extra.append(element('summary','',tools.label(['表名和自定义列名','Table and column names'])));
      for(const field of inputs.slice(3))extra.append(field.closest('.field')??field);
      for(const item of inputs.slice(1,3)){
        item.checked=item.value==='yes';
        item.closest('.field')?.classList.add('sheet-table-checkbox');
        item.onchange=()=>{item.value=item.checked?'yes':'no'};
      }
      const info=element('p','muted',tools.label(['将插入标题行，现有单元格下移。','A new header row shifts existing cells down.']));
      const sync=()=>{info.hidden=!!inputs[1]?.checked||!inputs[2]?.checked};
      form.addEventListener('change',sync);sync();
      inputs[2]?.closest('.field')?.after(info,extra);
      return undefined;
    },{label:tools.label(['创建表','Create table'])});
  };
  const chooseTableStyle=(anchor:HTMLElement)=>{
    const selectedTable=activeTable();
    tableStyleGallery(tools,anchor,object(selectedTable?.style),tableColors,name=>{
      if(selectedTable)dispatch(command('updateTable',{tableId:stringValue(selectedTable.id),style:{...object(selectedTable.style),name}}));
      else tools.app.act(()=>makeTable(anchor,name));
    });
  };
  const tableStyles=tools.action(['表格样式','Format as table'],'table-2',chooseTableStyle,{disabled:!sheetId||sheetProtected});
  const currentFilter=object(table?table.filter:sheet.autoFilter);
  const filterRef=stringValue(currentFilter.reference);
  const tableArea=tableBounds?sheetColumn(tableBounds.start.column)+tableBounds.start.row+':'+sheetColumn(tableBounds.end.column)+
    (tableBounds.end.row-numeric(table?.totalsRowCount)):'';
  const filterTarget=tableArea||filterRef||range;
  const filterActions=(clear:boolean)=>{
    const columns=records(currentFilter.columns).filter(col=>col.criteria);
    const now=new Date();
    const asOf=[now.getFullYear(),String(now.getMonth()+1).padStart(2,'0'),String(now.getDate()).padStart(2,'0')].join('-');
    return (clear?columns:columns.slice(0,1)).map(col=>command('setAutoFilterColumn',{
      ...(table?{tableId:stringValue(table.id)}:{}),reference:filterRef,columnId:Number(col.columnId),...(clear?{criteria:null,clearFilteredRows:true}:{criteria:{kind:'reapply',asOf}})}));
  };
  const runFilters=(commands:SingleEdit[]): SpreadsheetEdit | undefined =>commands.length===1?itemAt(commands,0):commands.length?{kind:'document.batch',commands}:undefined;
  const overlapsPivot=(ref:string)=>{
    const area=sheetRange(ref);
    return area && records(sheet.pivotReports).some(report=>{
      const p=sheetRange(stringValue(report.reference));
      return p && area.start.row<=p.end.row && area.end.row>=p.start.row
        && area.start.column<=p.end.column && area.end.column>=p.start.column;
    });
  };
  // Protection can allow the existing header drop-down, never the ribbon's
  // filter toggle, Show All or Reapply. Keep those commands unavailable.
  const filterAllowed=Boolean(singleSortTarget && !inPivot && !overlapsPivot(range) && !sheetProtected);
  const runClear=(anchor:HTMLElement,after:SingleEdit[]=[])=>{
    const actions=filterActions(true);
    const area=sheetRange(filterRef);
    const unknown=area&&!sheetProtected&&actions.length&&isList(sheet.unattributedHiddenRows)?
      sheet.unattributedHiddenRows.filter((n):n is number=>typeof n==='number'&&n>area.start.row&&n<=area.end.row):[];
    if(!unknown.length){dispatch(runFilters([...actions,...after]));return}
    reviewHiddenRows(tools,anchor,unknown,async importedRowVisibility=>{
      const current=selected();
      if(!target||current?.sheet!==target.sheet||current.cell!==target.cell||current.range!==target.range)
        throw new Error(tools.label(['选区已变化，请重新打开筛选。','Selection changed. Reopen the filter.']));
      const [first,...rest]=actions;
      if(!first)return;
      const command=runFilters([{...first,importedRowVisibility},...rest,...after]);
      if(command)await tools.dispatch(command);
    });
  };
  const applyFilter=(anchor:HTMLElement=view.pageTools)=>{
    if(!filterAllowed || !target) return;
    const live=selected();
    if(live?.sheet!==target.sheet || live.cell!==target.cell || live.range!==target.range) return;
    const toggle=table?command('updateTable',{tableId:stringValue(table.id),autoFilter:!filterRef}):
      command('setAutoFilter',{filter:filterRef?null:{reference:filterTarget,columns:[]}});
    if(filterTarget.includes(':')) {runClear(anchor,[toggle]);return}
    tools.app.act(async()=>{
      const proposal=await view.sheetData('selection-sort',{sheet:target.sheet,ranges:[target.range],cell:target.cell});
      const current=selected();
      if(current?.sheet!==target.sheet||current.cell!==target.cell||current.range!==target.range)return;
      const reference=stringValue(proposal.expanded)||stringValue(proposal.range);
      if(overlapsPivot(reference))throw new Error(tools.label(['请使用透视字段筛选。','Use the PivotTable field filter.']));
      if(!reference.includes(':'))throw new Error(tools.label(['请选择带有表头的区域。','Select a range containing a header row.']));
      await tools.dispatch(command('setAutoFilter',{filter:{reference,columns:[]}}));
    });
  };

  const dataSplit=(main:HTMLButtonElement,arrow:HTMLButtonElement)=>{
    const control=splitTool(tools.primary(main),arrow);
    control.classList.add('sheet-data-split');
    return control;
  };
  const spelling=()=>{
    const check=launchTool('spelling',['拼写检查','Spelling'],'spell-check');
    check.setAttribute('aria-keyshortcuts','F7');
    check.dataset.hint+=' · F7';
    const arrow=tools.action(['拼写检查菜单','Spelling menu'],'chevron-down',anchor=>tools.app.popups.menu(anchor.getBoundingClientRect(),[
      {label:tools.label(['拼写检查(S)…','Spelling…']),shortcut:'F7',icon:'spell-check',run:()=>check.click()},
      {label:tools.label(['设置拼写检查语言(C)…','Set proofing language…']),icon:'languages',
        run:()=>openSpellingLanguage(tools.app,anchor)},
    ],{minWidth:244}),{compact:true,disabled:check.disabled});
    arrow.setAttribute('aria-haspopup','menu');
    return splitTool(check,arrow);
  };
  const toggleFilter=(data=false)=>{
    const toggleCommand=tools.action(['自动筛选','AutoFilter'],'filter',applyFilter,{disabled:!filterAllowed,pressed:Boolean(filterRef)});
    toggleCommand.dataset.hint=tools.label(table?['表格列筛选','Table column filter']:['工作表筛选','Worksheet filter'])+' · '+filterTarget;
    const label=tools.label(['筛选','Filter']);
    const title=toggleCommand.querySelector('.office-action-label');
    if(data && title)title.textContent=label;
    const menu=tools.menu(['筛选选项','Filter options'],'chevron-down',[
      {label,icon:'filter',checked:Boolean(filterRef),toggle:true,shortcut:'⇧⌘L',run:()=>applyFilter(toggleCommand)},
      {label:tools.label(['高级筛选','Advanced filter']),icon:'list-filter',
        run:()=>rangeTools.advanced(toggleCommand,filterTarget,table?.id,filterActions(true),formulaTools.pick)},
    ],true,'position');
    menu.disabled=!filterAllowed;
    return data?dataSplit(toggleCommand,menu):splitTool(toggleCommand,menu);
  };
  const filterState=()=>tools.rows(
    [tools.action(['全部显示','Show all records'],'filter-x',anchor=>runClear(anchor),
      {disabled:!filterAllowed||!filterActions(true).length})],
    [tools.command(['重新应用','Reapply filter'],'refresh-cw',filterAllowed?runFilters(filterActions(false)):undefined)]);
  const crossesTable=tables.some(entry=>{
    const bounds=sheetRange(stringValue(entry.range));
    if(!bounds||first.row>bounds.end.row||last.row<bounds.start.row||
      first.column>bounds.end.column||last.column<bounds.start.column)return false;
    return first.row<bounds.start.row||last.row>bounds.end.row||
      first.column<bounds.start.column||last.column>bounds.end.column;
  });
  const canSort=singleSortTarget&&!inPivot&&!crossesTable&&(!sheetProtected||sheetProtection.sort===false);
  const toggleTableHeader=(anchor:HTMLElement,info:Fields)=>{
    const shown=numeric(info.headerRowCount)>0;
    const edit=tableCommand('header',{tableId:stringValue(info.id),...(shown?{show:false,clearLabels:true}:{show:true})});
    if(shown&&filterRef)runClear(anchor,[edit]);else dispatch(edit);
  };
  const toggleTableTotals=(info:Fields)=>dispatch(tableCommand('totals',{tableId:stringValue(info.id),...(numeric(info.totalsRowCount)>0
    ?{show:false}:{show:true,lastColumn:true,label:tools.label(['汇总','Total'])})}));
  bindFilter(applyFilter,(node,selection,pickText)=>{
    const label=(zh:string,en:string)=>tools.label([zh,en]);
    const local=activeTable(),box=local && sheetRange(stringValue(local.range)),one=(selection.ranges?.length??1)===1;
    const safe=one&&selection.writable!==false;
    const shortcut=navigator.platform.startsWith('Mac')?'⌘':'Ctrl+';
    const current=()=>selected()?.cell===selection.cell&&selected()?.sheet===selection.sheet&&selected()?.range===selection.range;
    const header=box?box.start.row+numeric(local?.headerRowCount):0;
    const bottom=box?box.end.row-numeric(local?.totalsRowCount):0;
    const column=sheetColumn(selection.column);
    const choose=(zh:string,en:string,ref:string)=>({label:label(zh,en),run:()=>formulaTools.locate(selection.sheet,ref)});
    const tableItems=local&&box?[{
      label:label('选择','Select'),icon:'scan',run:()=>{},children:[
        choose('表格列','Table column',column+header+':'+column+bottom),
        choose('工作表中的表格行','Table row',sheetColumn(box.start.column)+selection.row+':'+sheetColumn(box.end.column)+selection.row),
        choose('整个表格','Entire table',stringValue(local.range)),
      ],
    },{
      label:label('表格','Table'),icon:'table-2',run:()=>{},children:[
        {label:label('标题行','Header row'),checked:header>box.start.row,disabled:sheetProtected,run:()=>{
          if(current())toggleTableHeader(node,local);
        }},
        {label:label('汇总行','Totals row'),checked:numeric(local.totalsRowCount)>0,disabled:sheetProtected,run:()=>{
          if(current())toggleTableTotals(local);
        }},
        {label:label('表格样式','Table style'),disabled:sheetProtected,run:()=>chooseTableStyle(node)},
      ],
    }]:undefined;
    const ordinary=local?undefined:[{
      label:label('筛选','Filter'),icon:'filter',disabled:!filterAllowed,run:()=>{},children:[
        {label:label('自动筛选','AutoFilter'),checked:Boolean(filterRef),run:()=>applyFilter(node)},
        {label:label('全部显示','Show all records'),disabled:!filterActions(true).length,run:()=>runClear(node)},
      ],
    },{
      label:label('排序','Sort'),icon:'arrow-down-up',disabled:!canSort,run:()=>{},children:[
        {label:label('升序','Ascending'),run:()=>sort(node,'quick','ascending')},
        {label:label('降序','Descending'),run:()=>sort(node,'quick','descending')},
        {label:label('自定义排序','Custom sort'),run:()=>sort(node,'dialog')},
      ],
    },{
      label:label('插入图表','Insert chart'),icon:'chart-column',disabled:!safe||sheetProtected||!selection.range.includes(':'),
      run:()=>{if(current())quickChart('bar',['插入图表','Insert chart'],'chart-column',true).click()},
    }];
    return {...optionalField('table', tableItems),...optionalField('ordinary', ordinary),
      choose:{label:label('从下拉列表中选择','Pick from drop-down list'),disabled:!safe||selection.cell!==selection.range,run:pickText},
      commands:[
        {label:label('插入批注','Insert comment'),separated:true,shortcut:'⇧F2',icon:'message-square-plus',disabled:!canAnnotate,
          run:()=>{if(current())annotations.open(node,rootMessage?'editThread':'newNote')}},
        {label:label('超链接','Hyperlink'),icon:'link',shortcut:shortcut+'K',disabled:!safe||sheetProtected,
          run:()=>editSheetHyperlink(tools,node,selection.sheet,selection.range,selection.hyperlink,selection,sheets)},
        {label:label('格式刷','Format painter'),icon:'paintbrush',disabled:!one||!sheetSelectionStyle(selection,sheetProtection,{}),
          run:()=>{if(current())painter.toggle(selection)}},
        {label:label('表格样式','Format as table'),icon:'table-2',disabled:!one||sheetProtected,run:()=>chooseTableStyle(node)},
      ]};
  });
  const layout=readSheetLayout(sheet.layout) ?? {};
  const axes=sheetAxes(layout);
  const currentSize=(axis:SheetAxis)=>axis==='column' ? sheetColumnFieldWidth(layout,first.column)
    : Number(sheetRowPoints(axes.rows.size(first.row)).toFixed(2));
  const dimensions=(axis:SheetAxis,n:number)=>sheetAxisSizes(sheetId??'',axis,[{min:first[axis],max:last[axis]}],n);
  const outline=sheetOutlineActions(tools.app,target,readOutlineGroups(sheet.outlineGroups ?? []),
    sheetProtection,cmd=>tools.dispatch(cmd));
  const groupSelection=tools.action(['创建组','Group'],'group',()=>outline.edit('group'),{disabled:!outline.canEdit});
  const ungroupSelection=tools.action(['取消组合','Ungroup'],'ungroup',()=>outline.edit('ungroup'),{disabled:!outline.canEdit});
  const outlineMenu=tools.menu(['取消组合选项','Ungroup options'],'chevron-down',[
    {label:tools.label(['取消组合','Ungroup']),icon:'ungroup',shortcut:'⌥⇧←',disabled:!outline.canEdit,run:()=>outline.edit('ungroup')},
    {label:tools.label(['清除分级显示','Clear outline']),icon:'list-x',disabled:!outline.canClear,run:outline.clear},
  ],true,'position');
  outlineMenu.disabled=!outline.canEdit&&!outline.canClear;
  const outlineDetail=(hide:boolean)=>{
    const run=hide?outline.collapse:outline.expand;
    const control=tools.action(hide?['折叠','Collapse']:['展开','Expand'],hide?'panel-top-close':'panel-top-open',
      ()=>run?.(),{disabled:!run});
    control.dataset.hint=tools.label(hide?['隐藏明细数据','Hide detail']:['显示明细数据','Show detail']);
    return control;
  };
  groupSelection.dataset.hint=tools.label(['创建组','Group'])+' (Shift+Option+→)';
  ungroupSelection.dataset.hint=tools.label(['取消组合','Ungroup'])+' (Shift+Option+←)';
  const sizeAction=(axis:SheetAxis)=>{
    const column=axis==='column';
    const label=tools.label(column?['列宽','Column width']:['行高','Row height']);
    return {label,icon:column?'move-horizontal':'move-vertical',disabled:!target||sheetProtected,run:()=>{
      tools.app.form(cellOperations,[{...sheetNumberField(tools.app,'size',column?['列宽','Column width']:['行高','Row height'],currentSize(axis),
        {minimum:0,maximum:column?255:409.5,increment:column?.25:1,unit:column?['字符','char']:['磅','pt']}),label,step:'any'}],
        v=>tools.dispatch(dimensions(axis,Number(v.size))));
    }};
  };
  const subtotal=launchTool('subtotal',['分类汇总','Subtotals'],'list-tree');
  if((target?.ranges?.length??1)>1){
    subtotal.disabled=true;
    subtotal.title=subtotal.dataset.hint=tools.label(['请选择一个连续区域。','Select a single contiguous area.']);
  }
  if(blockedTable){
    subtotal.disabled=true;
    subtotal.title=subtotal.dataset.hint=tools.label(['不能在表格内分类汇总，请先转换为区域。','Convert the table to a range before adding subtotals.']);
  }
  const whatIf=tools.action(['模拟分析','What-if analysis'],'chart-no-axes-combined',anchor=>{
    const entries=[
      ['whatIfSeek',['单变量求解','Goal Seek']],['solver',['规划求解','Solver']],
      ['whatIfTable',['模拟运算表','Data table']],['whatIfScenario',['方案管理器','Scenario manager']],
    ] as const;
    tools.app.popups.menu(anchor,entries.map(([mode,caption])=>({label:tools.label(caption),disabled:mode==='whatIfTable'&&!!blockedTable,run:()=>{
      const item=selected();if(item)dataTool(mode,anchor,item);
    }})));
  },{disabled:!target});
  const tableWhatIf=launchTool('whatIfTable',['模拟运算表','Data table'],'table-2');
  if(blockedTable){
    tableWhatIf.disabled=true;
    tableWhatIf.title=tableWhatIf.dataset.hint=tools.label(['请在表格外选择模拟运算表区域。','Select a range outside a table.']);
  }
  const sortOptions=()=>{
    const direct=(order:'ascending'|'descending')=>sort(menu,'quick',order);
    const menu=tools.menu(['排序选项','Sort options'],'chevron-down',[
      {label:tools.label(['升序','Ascending']),run:()=>direct('ascending')},
      {label:tools.label(['降序','Descending']),run:()=>direct('descending')},
      {label:tools.label(['自定义排序','Custom sort']),run:()=>sort(menu,'dialog')},
    ],true,'position');
    menu.disabled=!canSort;
    return menu;
  };
  const sortSplit=(data=false)=>(data?dataSplit:splitTool)(
        tools.action(['排序', 'Sort'],'arrow-down-up',anchor=>sort(anchor,'quick'),{disabled:!canSort}),
        sortOptions());
  const books=workbookTools(tools,view.localData,sheets,selected,structureLocked);
  const localPanels=localSheetPanels(view,sheets,sheet,selected,!sheetId||sheetProtected,formulaTools.pick,formulaTools.read);
  const duplicateTools=sheetDuplicates({tools,selected,read:formulaTools.read,pick:formulaTools.pick,
    preview:formulaTools.previewSort,sheets,locked:structureLocked});
  const rangeTools=rangeOperations(tools,formulaTools.read,sheets,selected);
  const diagonalHeader=sheetDiagonalHeader(tools,selected,formulaTools.read,rangeTools.batch);
  const pictureExport=sheetPictureExport(tools,selected,formulaTools.read);
  const pictureImports=sheetPictureImport(view,selected,formulaTools.read,rangeTools.batch,formulaTools.pick,formulaTools.pictureUrl,sheetName);
  const pictures=(add=false)=>{
    const open=tools.action(add?['添加图片','Add picture']:['图片','Pictures'],'image',origin=>{
      const toolbar=element('div','menu sheet-picture-placement');
      toolbar.setAttribute('role','group');
      toolbar.setAttribute('aria-label',tools.label(['放置方式','Placement']));
      const key=palette.storage+':picture-placement';
      let cell=localStorage.getItem(key)==='cell';
      const update=(next:boolean)=>{
        cell=next;
        localStorage.setItem(key,cell?'cell':'floating');
        floating.setAttribute('aria-pressed',String(!cell));
        embedded.setAttribute('aria-pressed',String(cell));
      };
      const floating=button(tools.label(['浮动式图片','Floating picture']),()=>update(false));
      const embedded=button(tools.label(['嵌入到单元格','Place in cell']),()=>update(true));
      toolbar.append(floating,embedded);
      floating.setAttribute('aria-pressed',String(!cell));embedded.setAttribute('aria-pressed',String(cell));
      tools.app.popups.menu(origin,[
        {label:tools.label(['本地图片','Local picture']),run:()=>{
          const selection=selected();
          if(!selection)return;
          view.file(['选择本地图片','Choose a local picture'],origin,['png','jpeg','jpg','gif'],data=>{
            if(selected()?.sheet!==selection.sheet||selected()?.cell!==selection.cell)throw new Error(tools.label(['选区已变化','The selection has changed']));
            const image={sheetId:selection.sheet,mimeType:data.mime,dataBase64:data.base64};
            return tools.dispatch(cell?command('insertCellImage',{...image,cell:selection.cell,alt:data.name.replace(/\.[^.]+$/u,'')}):
              command('addImage',{...image,name:data.name,anchor:{...anchor,from:{row:selection.row,column:selection.column,rowOffset:0,columnOffset:0}}}));
          });
        }},
        {label:tools.label(['批量插图','Insert pictures']),run:()=>itemAt(pictureImports, cell?1:0).run()},
        ...pictureImports,
        ...([['cell','插入单元格图片','Pictures in cells'],['float','插入浮动图片','Floating pictures']] as const).map(([mode,zh,en])=>({
          label:tools.label([zh,en]),disabled:!target||sheetProtected,run:()=>{
            const selection=selected();if(!selection)return;
            view.files([zh,en],['png','jpeg','jpg','gif'],async images=>{
              if(selected()?.sheet!==selection.sheet||selected()?.range!==selection.range)return;
              const width=last.column-first.column+1;
              if(range.includes(':')&&images.length>width*(last.row-first.row+1))throw new Error(tools.label(['选区不足以放下所有图片','Choose a larger range for all pictures']));
              const commands=images.map((data,index)=>{
                const row=first.row+Math.floor(index/width),column=first.column+index%width;
                const image={mimeType:data.mime,dataBase64:data.base64};
                return mode==='cell'?command('insertCellImage',{...image,cell:sheetColumn(column)+row,alt:data.name}):
                  command('addImage',{...image,name:data.name,anchor:{kind:'oneCell',from:{row,column,rowOffset:0,columnOffset:0},
                    width:Math.max(1,axes.columns.size(column)),height:Math.max(1,axes.rows.size(row))}});
              });
              if(commands.length)await tools.dispatch({kind:'document.batch',commands});
            });
          },
        })),
      ],{toolbar});
    },{disabled:!target||sheetProtected});
    open.setAttribute('aria-haspopup','menu');
    const arrow=icon('chevron-down');arrow.classList.add('office-menu-arrow');open.append(arrow);
    return open;
  };
  const pictureOcr=sheetPictureOcr(view,selected,formulaTools.read,rangeTools.batch);
  const imageEdits=sheetPictureTools(tools,selected,formulaTools.read,rangeTools.batch,sheetPictureEffects(tools),pictureExport.open,
    drawing?.kind==='image'?stringValue(drawing.id):undefined);
  const pictureEditMenu=()=>tools.menu(['批量处理','Batch pictures'],'images',[
    {label:tools.label(['批量导出','Export']),children:pictureExport.menus,run:()=>{}},
    {label:tools.label(['批量调整','Adjust']),children:imageEdits.slice(4,8),run:()=>{}},
    ...imageEdits.slice(0,4),
    {label:tools.label(['图片颜色','Picture colors']),children:imageEdits.slice(8),run:()=>{}},
  ]);
  const objectRemoval=sheetObjectRemoval(tools,selected,formulaTools.read,rangeTools.batch);
  const clearPictures=sheetObjectRemoval(tools,selected,formulaTools.read,rangeTools.batch,'pictures-and-text');
  const copyTools=sheetCopyTools(tools,selected,formulaTools.read,rangeTools.batch,formulaTools.pick);
  const matchTables=sheetMatchTools(tools,selected,formulaTools.read,rangeTools.batch,formulaTools.pick);
  const outputs=tools.menu(['整表拆分与合并','Split and merge whole worksheets'],'combine',()=>
    books.outputs(outputs).filter(entry=>entry.operation==='whole'||entry.operation==='byCount'));
  outputs.disabled=!target;
  const splitTables=tools.menu(['拆分表格','Split table'],'table-properties',()=>[
    {label:tools.label(['工作表按内容拆分','Split worksheet by contents']),icon:'table-2',disabled:!singleSortTarget,
      run:()=>{const item=selected();if(item)dataTool('splitWorksheet',splitTables,item)}},
    ...books.outputs(splitTables).filter(entry=>entry.operation==='split').map(item=>({...item,icon:'files'})),
  ],false,'element',{});
  splitTables.disabled=!target;
  const mergeTables=tools.menu(['合并表格','Combine tables'],'combine',()=>{
    const byMode=books.outputs(mergeTables);
    const output=(mode:string,icon:string)=>{
      const item=byMode.find(entry=>entry.operation===mode);
      if(!item)throw new Error('Unknown workbook output '+mode);
      return {...item,icon};
    };
    return [output('append','rows-3'),output('same','panels-top-left'),{...matchTables,icon:'table-properties'},
      {...output('combine','combine'),separated:true},output('regroup','files')];
  },false,'element',{});
  mergeTables.disabled=!target;
  const advancedSplit=sheetAdvancedSplit(tools,selected,formulaTools.read,rangeTools.batch,formulaTools.pick);
  const textColumns=()=>{
    const disabled=!target||sheetProtected;
    const launch=(mode:'split'|'smartSplit',anchor:HTMLElement)=>{
      const selection=selected();
      if(selection&&!disabled)dataTool(mode,anchor,selection);
    };
    const main=tools.action(['分列','Text to columns'],'columns-2',anchor=>launch('split',anchor),{disabled});
    const choices=tools.menu(['分列选项','Text to columns options'],'chevron-down',[
      {label:tools.label(['分列','Text to columns']),icon:'columns-2',disabled,run:()=>launch('split',main)},
      {label:tools.label(['智能分列','Smart text to columns']),icon:'scan-text',disabled,run:()=>launch('smartSplit',main)},
      {...advancedSplit,...optionalField('disabled', disabled||advancedSplit.disabled)},
    ]);
    choices.disabled=disabled;
    return dataSplit(main,choices);
  };
  const annotationActions=sheetAnnotationTools(tools,selected,formulaTools.read,rangeTools.batch,formulaTools.pick);
  const fileLinks=sheetFileLinks(tools,selected,formulaTools.read,rangeTools.batch,next=>{
    let directory='';
    openPathPicker(tools.app,{kind:'directory',title:tools.label(['选择文件夹','Choose folder']),
      ...optionalField('workspace', view.localData.scope.workspace),accept:tools.app.tr('confirm'),
      confirm:async paths=>{directory=paths[0]??''},accepted:()=>{if(directory)next(directory)}});
  },path=>tools.app.api('workspace.browse',{workspace:view.localData.scope.workspace,path,skipSymbolicLinks:true}).then(readPathListing));
  const blankRows=sheetBlankRows(tools,selected,formulaTools.read,rangeTools.batch);
  const organization=sheetOrganizeTools(tools,rangeTools.active,formulaTools.read,rangeTools.batch);
  const assisted=sheetFormulaTools(tools,selected,formulaTools.read,rangeTools.batch,formulaTools.pick);
  const assistedAction=(operation:string)=>{
    const action=assisted.find(item=>item.operation===operation);
    if (!action) throw new Error('Missing worksheet formula action '+operation);
    return action;
  };
  const series=tools.action(['填充序列','Fill series'],'list-ordered',anchor=>tools.app.form(anchor,[
        {id:'mode',label:tools.label(['序列类型','Series type']),options:[
          {value:'linear',label:tools.label(['等差序列','Linear series'])},
          {value:'growth',label:tools.label(['等比序列','Growth series'])},
          {value:'date',label:tools.label(['日期序列','Date series'])},
          {value:'repeat',label:tools.label(['重复首格','Repeat the first cell'])},
        ]},
        {id:'step',label:tools.label(['步长或倍率','Step or multiplier']),type:'number',value:'1',step:'any'},
        {id:'unit',label:tools.label(['日期单位','Date unit']),options:[
          {value:'day',label:tools.label(['日','Day'])},{value:'week',label:tools.label(['周','Week'])},
          {value:'month',label:tools.label(['月','Month'])},{value:'year',label:tools.label(['年','Year'])},
        ]},
        {id:'visibility',label:tools.label(['填充范围','Fill scope']),value:target?.visibleRange?'visible':'all',options:[
          ...(!target?.visibleRange ? [{value:'all',label:tools.label(['所有单元格','All cells'])}] : []),
          {value:'visible',label:tools.label(['仅可见单元格','Visible cells only'])},
        ]},
      ], values=>{
        const mode=values.mode;
        if(mode!=='linear' && mode!=='growth' && mode!=='date' && mode!=='repeat') return;
        return fillSelection({mode,step:Number(values.step),...optionalField('unit', values.unit),
        visibleOnly:values.visibility==='visible'});
      }),{disabled:!target || (target.ranges?.length ?? 1)>1 && !target.visibleRange});
  const fills=seriesTools({tools,selected,grouped:formulaTools.groupedSheets,read:formulaTools.read});
  const directionFill=()=>{
    const directions=([
      ['down',['向下填充','Fill down']],['right',['向右填充','Fill right']],
      ['up',['向上填充','Fill up']],['left',['向左填充','Fill left']],
    ] as const).map(([direction,caption])=>{
      const disabled=!target||target.writable===false||((target.ranges?.length??1)>1&&!target.visibleRange)||
        (direction==='down'&&last.row===1)||(direction==='right'&&last.column===1)||
        (direction==='up'&&first.row===1048576)||(direction==='left'&&first.column===16384);
      return {label:tools.label(caption),icon:'arrow-'+direction,
        ...optionalField('shortcut', direction==='down'?'⌘D':direction==='right'?'⌘R':undefined),disabled,
        run:()=>tools.app.act(()=>fillSelection({mode:'direction',direction,visibleOnly:!!target?.visibleRange||!!filterRef}))};
    });
    const grouped=formulaTools.groupedSheets().filter(id=>id!==sheetId);
    const now=new Date();
    const y=now.getFullYear(),m=String(now.getMonth()+1).padStart(2,'0'),d=String(now.getDate()).padStart(2,'0');
    const serial=(Date.UTC(y,now.getMonth(),now.getDate())-(dateSystem()==='1904'?Date.UTC(1904,0,1):Date.UTC(1899,11,30)))/86400000;
    const dates=[[y+m+d,'yyyymmdd'],[y+'年'+m+'月'+d+'日','yyyy"年"mm"月"dd"日"'],[y+'-'+m+'-'+d,'yyyy-mm-dd'],[y+'.'+m+'.'+d,'yyyy.mm.dd'],[y+'/'+m+'/'+d,'yyyy/mm/dd']] as const;
    const dateItems=dates.map(([title,numberFormat])=>({label:title,run:()=>dispatch({kind:'document.batch',commands:[
      {kind:'sheet.setCell',sheet:sheetId,cell,value:serial},command('setRangeStyle',{range:cell,style:{numberFormat}}),
    ]})}));
    const control=tools.action(['填充','Fill'],'arrow-down-to-line',anchor=>tools.app.popups.menu(anchor,[
      ...directions,
      {label:tools.label(['录入123序列…','Numbering…']),icon:'list-ordered',children:rangeTools.fillTools.slice(0,3),run:()=>{}},
      {label:tools.label(['计算并录入排名','Calculate ranks']),icon:'chart-no-axes-column',run:assistedAction('rank').run},
      {...itemAt(rangeTools.fillTools, 3),label:tools.label(['填充空白单元格…','Fill blank cells…']),icon:'table-cells-merge'},
      {...itemAt(rangeTools.textMenus, 0),label:tools.label(['批量插入文本到单元格','Insert text into cells']),icon:'text-cursor-input'},
      {label:tools.label(['录入当前日期','Enter current date']),icon:'calendar',children:dateItems,run:()=>{}},
      {label:tools.label(['至同组工作表…','Across worksheets…']),separated:true,
        disabled:!grouped.length||target?.writable===false||(target?.ranges?.length??1)>1,run:fills.across},
      {label:tools.label(['序列…','Series…']),disabled:series.disabled||target?.writable===false,run:fills.openSeries},
      {label:tools.label(['智能填充','Smart fill']),icon:'wand-sparkles',shortcut:'⌘E',disabled:!!grouped.length||!target||target.writable===false,
        run:()=>{if(target)dataTool('smartFill',anchor,target)}},
    ]),{disabled:!target});
    control.setAttribute('aria-haspopup','menu');return control;
  };
  const selectedCount=(axis:SheetAxis)=>last[axis]-first[axis]+1;
  const cellOperations=tools.menu(['插入与删除', 'Insert and delete'], 'table-properties', [
        {label:tools.label(['已选 '+selectedCount('row')+' 行 × '+selectedCount('column')+' 列',
          selectedCount('row')+' rows × '+selectedCount('column')+' columns']),disabled:true,run:()=>{}},
        sizeAction('row'),sizeAction('column'),
        autoFit('row',['按内容调整行高','AutoFit Row Height'],'move-vertical'),
        autoFit('column',['按内容调整列宽','AutoFit Column Width'],'move-horizontal'),
        visibility(['隐藏所选行','Hide selected rows'],'row',true),
        visibility(['隐藏所选列','Hide selected columns'],'column',true),
        visibility(['取消隐藏所选行','Unhide selected rows'],'row',false),
        visibility(['取消隐藏所选列','Unhide selected columns'],'column',false),
        tools.item(['插入行', 'Insert rows'], sheetId && (!sheetProtected || sheetProtection.insertRows===false) ? command('insertRows', { beforeRow: first.row, count: last.row - first.row + 1 }) : undefined),
        tools.item(['插入列', 'Insert columns'], sheetId && (!sheetProtected || sheetProtection.insertColumns===false) ? command('insertColumns', { beforeColumn: first.column, count: last.column - first.column + 1 }) : undefined),
        tools.item(['删除行', 'Delete rows'], sheetId && (!sheetProtected || sheetProtection.deleteRows===false) ? command('deleteRows', { startRow: first.row, count: last.row - first.row + 1 }) : undefined),
        tools.item(['删除列', 'Delete columns'], sheetId && (!sheetProtected || sheetProtection.deleteColumns===false) ? command('deleteColumns', { startColumn: first.column, count: last.column - first.column + 1 }) : undefined),
        tools.item(['插入单元格，右移', 'Insert cells, shift right'], target && !sheetProtected && (target.ranges?.length ?? 1)===1
          ? command('insertCells', { range,direction:'right' }) : undefined),
        tools.item(['插入单元格，下移', 'Insert cells, shift down'], target && !sheetProtected && (target.ranges?.length ?? 1)===1
          ? command('insertCells', { range,direction:'down' }) : undefined),
        tools.item(['删除单元格，左移', 'Delete cells, shift left'], target && !sheetProtected && (target.ranges?.length ?? 1)===1
          ? command('deleteCells', { range,direction:'left' }) : undefined),
        tools.item(['删除单元格，上移', 'Delete cells, shift up'], target && !sheetProtected && (target.ranges?.length ?? 1)===1
          ? command('deleteCells', { range,direction:'up' }) : undefined),
      ]);
  const findTools=()=>menuSplit(tools.menu(['查找','Find'],'search',[
    {label:tools.label(['查找','Find']),shortcut:'⌘F',run:()=>view.search()},
    {label:tools.label(['替换','Replace']),shortcut:'⌃H',run:()=>view.search(true)},
    {label:tools.label(['定位','Go to']),shortcut:'⌘G',run:formulaTools.goTo},
    {label:tools.label(['选择对象','Select objects']),run:formulaTools.selectObjects},
    {label:tools.label(['选择窗格','Selection pane']),run:taskPanes.showSelection},
  ],false,'position'), ['查找与选择','Find and select']);
  const conditions=()=>{
    const manage=(anchor:HTMLElement)=>{const selection=selected();if(selection)conditionalFormat(anchor,selection)};
    const main=tools.action(['条件格式','Conditional formatting'],'palette',manage,{disabled:!sheetId});
    const arrow=tools.menu(['条件格式选项','Conditional formatting options'],'chevron-down',
      ()=>conditionalMenu(tools,main,selected,formulaTools.pick,()=>manage(main),rangeTools.remove,stringValue(activeTable()?.range)),
      true,'position');
    arrow.disabled=!sheetId||sheetProtected;
    return splitTool(main,arrow);
  };
  const menuSplit = (main: HTMLButtonElement, caption: Caption) => {
    main.querySelector('.office-menu-arrow')?.remove();
    const arrow = tools.action(caption, 'chevron-down', () => main.click(), {compact:true, disabled:main.disabled});
    arrow.setAttribute('aria-haspopup', 'menu');
    // The arrow reopens the main action's menu. Avoid a duplicate search hit.
    arrow.toggleAttribute('data-search-duplicate', true);
    return splitTool(main, arrow);
  };
  const viewChecks=[
    displayCheck(tools.command(['网格线', 'Gridlines'], 'grid-2x2', changeView({ showGridLines: viewState.showGridLines === false }), { pressed: viewState.showGridLines !== false })),
    displayCheck(tools.command(['行号列标', 'Row and column headings'], 'table-2', changeView({ showRowColumnHeaders: viewState.showRowColumnHeaders === false }), { pressed: viewState.showRowColumnHeaders !== false })),
    ...(sheet.hasDataTypeIcons ? [tools.command(['数据类型图标', 'Data type icons'], 'table-2',
      changeView({ showDataTypeIcons: viewState.showDataTypeIcons === false }), { pressed: viewState.showDataTypeIcons !== false })] : []),
    displayCheck(taskPanes.toggle)
  ];
  const checks=view.pageTools.querySelector('.worksheet-view-checks');
  if(checks){
    checks.querySelectorAll('.office-action').forEach(control=>control.remove());
    checks.append(...viewChecks);
  }
  const controlTools=(()=>{
      const formControl=object(drawing?.control), id=drawing?.id;
      if(!formControl.kind || !id)return;
      const type=stringValue(formControl.kind), list=type==='list'||type==='combo', number=type==='scroll'||type==='spin';
      const items=isList(formControl.items)?formControl.items.join('\n'):'';
      const fields=[
        field('name',['控件标题','Caption'],stringValue(formControl.label)),
        field('disabled',['可用状态','Availability'],formControl.disabled?'1':'0','text',[['0',['启用','Enabled']],['1',['停用','Disabled']]]),
        ...(list?[field('items',['列表项（每行一项）','List items (one per line)'],items,'textarea')]:[]),
        ...(number?[field('min',['最小值','Minimum'],stringValue(formControl.min),'number'),
          field('max',['最大值','Maximum'],stringValue(formControl.max),'number'),field('step',['步长','Step'],stringValue(formControl.step),'number')]:[]),
        ...(list||number?[field('value',list?['选中项序号','Selected index']:['当前值','Current value'],stringValue(formControl.value),'number')]:[]),
      ];
      const change=sheetProtected?undefined:(values:Record<string,string>)=>
        command('setFormControlProperties',{controlId:stringValue(formControl.id),...optionalField('name',values.name),disabled:values.disabled==='1',
          // A displayed range is a snapshot. Sending it as literal items detaches the control from its cells.
          ...(list&&values.items!==items?{items:(values.items??'').split(/\r?\n/u)}:{}),
          ...(number?{min:Number(values.min),max:Number(values.max),step:Number(values.step)}:{}),
          ...(list||number?{value:Number(values.value)}:{})});
      const settings=tools.form(['控件属性','Control properties'],'settings',fields,change);
      const open=change?(anchor:HTMLElement)=>tools.app.form(anchor.getBoundingClientRect(),fields.map(({ options, ...spec })=>({
        ...spec,label:tools.label(spec.label),...(spec.type==='number' && {step:'any'}),
        ...(options && { options: options.map(([value, caption]) => ({ value, label: tools.label(caption) })) }),
      })),v=>tools.dispatch(change(v))):undefined;
      return {type,settings,open};
  })();
  const insertion=shapeTools(tools,sheetId,formulaTools.drawingGrid,!sheetId||sheetProtected,controlTools?.open);
  const files=localFileTools(view,selected,!sheetId||sheetProtected);
  const tabs = [
    tools.tab('home', ['开始', 'Home'],
      tools.group(['剪贴板', 'Clipboard'],
        tools.primary(tools.action(['格式刷', 'Format painter'], 'paintbrush', () => { const active=selected(); if (active) painter.toggle(active,painter.mode==='persistent') },
          { pressed: Boolean(painter.mode), disabled: !target || sheetProtected && sheetProtection.formatCells !== false })),
        sheetPasteControl(tools,clipboard,target,copyTools),
        tools.rows([tools.action(['剪切选区', 'Cut range'], 'scissors', () => tools.app.act(clipboard.cut),
          { disabled: !target || (target.ranges?.length??1)>1, compact:true })],[sheetCopyControl(tools,clipboard,target)])),
      tools.group(['字体', 'Font'],tools.rows([family,size,stepSize(tools,style,styleCommand,true),stepSize(tools,style,styleCommand,false)],
        [...decorations,typography,rangeTools.clear(sheetProtected,[clearPictures],true)])),
      tools.group(['对齐', 'Alignment'], tools.rows([...verticalAlignment,indent(-1),indent(1),wrap,
        tools.menu(['文字方向', 'Text orientation'], 'rotate-ccw', [
          {label:tools.label(['设置文字方向…','Format text orientation…']),disabled:!styleCommand({}),run:()=>{
            const selection=selected();if(selection)editCellFormat(view.pageTools,selection,'alignment');
          }},
          ...rotations.map(([value, caption]) => tools.item(caption, styleCommand({ alignment: { textRotation: Number(value) } }))),
        ], true, 'position'),
      ], [
        ...horizontalAlignment,
        splitTool(mergeControl,mergeArrow),
        tools.action(['取消合并', 'Unmerge cells'], 'split', () => unmerge(), { disabled: !selectionMerges(target).length }),
      ])),
      tools.group(['数字与样式', 'Numbers and styles'], tools.rows([
        numberSelector(),
        tools.menu(['数据类型转换','Convert data types'],'repeat-2',
          rangeTools.conversions(operation=>transformSelection({operation})),true,'position'),
        tools.action(['自定义格式', 'Custom number format'], 'hash', anchor => {
          const selection = selected();
          if (selection) editNumberFormat(anchor, selection);
        }, { compact:true, disabled: !styleCommand({}) }),
      ], [
        ...numberActions(tools,target,styleCommand),
      ])),
      tools.group(['单元格', 'Cells'], tools.rows([axisMenu(tools,selected,layout,currentSize,sheetProtection,blankRows)],
        [tools.action(['工作表','Worksheet'],'table-properties',formulaTools.openSheetMenu,{disabled:!sheetId})]),
      cellOperations, tools.form(['行高', 'Row height'], 'move-vertical', [field('height', ['高度（pt）', 'Height (pt)'], String(currentSize('row')), 'number')],
        sheetId ? values => dimensions('row',Number(values.height)) : undefined),
      tools.form(['列宽', 'Column width'], 'move-horizontal', [field('width', ['字符数', 'Characters'], String(currentSize('column')), 'number')],
        sheetId ? values => dimensions('column',Number(values.width)) : undefined),
      tools.form(['标准列宽','Default column width'],'columns-3',[
        field('width',['默认字符数','Default characters'],String(sheetColumnFieldWidth(layout)),'number')],
        !sheetId||sheetProtected?undefined:v=>command('setFormatProperties',{defaultColumnWidth:Number(v.width)})),
      tools.menu(['自动调整', 'AutoFit'], 'move', [
        autoFit('column', ['按内容调整列宽', 'AutoFit Column Width'], 'move-horizontal'),
        autoFit('row', ['按内容调整行高', 'AutoFit Row Height'], 'move-vertical'),
      ], false, 'position'),
      tools.menu(['行列可见性', 'Row and column visibility'], 'eye', [
        visibility(['隐藏所选行', 'Hide selected rows'], 'row', true), visibility(['隐藏所选列', 'Hide selected columns'], 'column', true),
        visibility(['取消隐藏所选行', 'Unhide selected rows'], 'row', false),
        visibility(['取消隐藏所选列', 'Unhide selected columns'], 'column', false),
      ], false, 'position')),
      tools.group(['样式','Styles'],tableStyles,tools.rows([
        sheetFormatPicker(tools,{caption:['单元格样式','Cell style'],value:stringValue(style.namedStyle),choices:styleOptions,
          mixed:mixedStyle('namedStyle'),gallery:true,preview:palette.preview,
          ...optionalField('apply', styleCommand({}) && styleOptions.length ? (value:string)=>dispatch(styleCommand({namedStyle:value})) : undefined)}),
      ], [
        conditions(),
        tools.form(['交替行色', 'Alternating row colors'], 'rows-3', [field('color', ['行填充颜色', 'Row fill color'], '#e6eff7', 'color')],
          sheetId && range.includes(':') ? ({ color }) => {
            const formula = `MOD(ROW()-${first.row},2)=0`;
            const existing = records(sheet.conditionalFormattingRules).find(rule => rule.type === 'expression'
              && isStringList(rule.ranges) && rule.ranges.length === 1 && rule.ranges[0] === range
              && isStringList(rule.formulas) && rule.formulas[0] === formula);
            return command('setConditionalFormattingRule', { type: 'expression', priority: typeof existing?.priority==='number'?existing.priority:1,
              ...(typeof existing?.id==='string' && { ruleId: existing.id }), ranges: [range], formulas: [formula], format: { fill: color } });
          } : undefined, 'position'),
        tools.command(['清除格式', 'Clear formatting'], 'eraser', styleCommand(null), { compact: true }),
        lockCell(),
      ])),
      tools.group(['数据操作','Data operations'],
        menuSplit(directionFill(), ['填充选项','Fill options']), splitTool(autoSum(), aggregate()), sortSplit(), toggleFilter(),
        menuSplit(freeze(true), ['冻结选项','Freeze options']), findTools()),
      tools.group(['工作表', 'Worksheets'], protectionAction(view,sheetId,sheetProtection,false,sheetProtected)),
      tools.group(['编辑', 'Editing'],
      tools.action(['替换', 'Replace'], 'replace', () => view.search(true)),
      splitTool(series,tools.menu(['批量填充','Batch fill'],'chevron-down',rangeTools.fillTools,true,'position')),
      tools.action(['转换与批量填写','Convert and fill selection'],'table-2',anchor => {
        const position=anchor.getBoundingClientRect();
        const act = (operation: 'to-number' | 'to-text') => tools.app.act(() => transformSelection({operation}));
        tools.app.popups.menu(position,[
          { ...assistedAction('join'),label:tools.label(['合并行/列内容至…','Combine row or column contents…']) },assistedAction('lookup'),
          advancedSplit,...copyTools,...rangeTools.textMenus,
          { label: tools.label(['文本转换成数值','Convert text to numbers']), icon:'hash', run: () => act('to-number') },
          { label: tools.label(['数字和日期转换成文本','Convert numbers and dates to text']), icon:'type', run: () => act('to-text') },
          { label: tools.label(['批量插入文字','Insert text in selection']), icon:'text-cursor', run: () => tools.app.form(position,[
            {id:'text',label:tools.label(['文字','Text']),type:'textarea'},
            {id:'placement',label:tools.label(['位置','Placement']),options:[
              {value:'replace',label:tools.label(['替换现有内容','Replace contents'])},
              {value:'prepend',label:tools.label(['放到前面','Prepend'])},
              {value:'append',label:tools.label(['放到后面','Append'])},
            ]},
          ], values => transformSelection({operation:'insert-text',text:values.text ?? '',placement:values.placement ?? 'replace'})) },
        ]);
      },{disabled:!target}),
        tools.action(['清除内容', 'Clear contents'], 'eraser', () => { if (target) tools.app.act(() => clearSheetSelection(tools,target)) }, { disabled: !sheetId }))),
    tools.tab('insert', ['插入', 'Insert'],
      tools.group(['表格', 'Tables'],
        launchTool('pivot', ['数据透视表', 'PivotTable'], 'table-properties'),pivotChart(),
        tools.action(['表格','Table'],'table-2',a=>tools.app.act(()=>makeTable(a)),{disabled:!sheetId||sheetProtected||!!blockedTable}),
        launchTool('pivotDetails', ['透视表详情', 'PivotTable details'], 'info'),
        launchTool('pivotFields', ['透视字段布局','Pivot fields and layout'], 'layout-list'),
        launchTool('pivotFieldFilter', ['透视字段筛选','Pivot field filter'], 'filter'),
        launchTool('pivotSlicer', ['插入透视表切片器','Insert PivotTable slicer'], 'list-filter')),
      tools.group(['插图','Illustrations'],pictures(),files.documentTool,localPanels.watermark(),
        worksheetIcons(tools,selected,!sheetId||sheetProtected),
        ...insertion.shapes,
        diagramTool(tools,false,sheet,selected,!sheetId||sheetProtected),diagramTool(tools,true,sheet,selected,!sheetId||sheetProtected),
      tools.action(['单元格图片', 'Picture in cell'], 'image-plus', control => {
        const selection = selected();
        if (!selection) return;
        view.file(['选择单元格图片', 'Choose picture for cell'], control, ['png', 'jpeg', 'jpg', 'gif'], data =>
          tools.dispatch(command('insertCellImage', { sheetId:selection.sheet, cell:selection.cell,
            alt: data.name.replace(/\.[^.]+$/u,''), mimeType: data.mime, dataBase64: data.base64 })));
      }, { disabled: !sheetId || sheetProtected }),
      tools.action(['浮动图片', 'Floating picture'], 'image-plus', control => {
        const selection = selected();
        if (!selection) return;
        const placement = { ...anchor, from: { row:selection.row, column:selection.column, rowOffset:0, columnOffset:0 } };
        view.file(['插入浮动图片', 'Insert floating picture'], control, ['png', 'jpeg', 'jpg', 'gif'], data =>
          tools.dispatch(command('addImage', { sheetId:selection.sheet, name: data.name,
            mimeType: data.mime, dataBase64: data.base64, anchor:placement })));
      }, { disabled: !sheetId || sheetProtected }),
        drawingForm(['插入形状','Insert shape'],'shapes','addShape',154,78,[
          field('name',['名称','Name'],tools.label(['形状','Shape'])),
          field('geometry',['形状','Shape'],'rect','text',drawingShapes),
          field('fill',['填充颜色','Fill color'],'#bfdbec','color'),
        ]),
        drawingForm(['插入文本框','Insert text box'],'text-cursor-input','addTextBox',264,92,[
          field('name',['名称','Name'],tools.label(['文本框','Text box'])),
          field('text',['文本框内容','Text box contents'],'','textarea'),
        ]),
        drawingForm(['插入艺术字','Insert WordArt'],'type','addWordArt',340,124,[
          field('name',['名称','Name'],tools.label(['艺术字','WordArt'])),
          field('text',['艺术字正文','WordArt text']),
          field('preset',['变形','Transform'],'textArchUp','text',drawingTextPresets),
          field('color',['文字颜色','Text color'],'#125a7c','color'),
        ])),
      tools.group(['图表', 'Charts'],
        quickChart('bar',['柱形图','Column chart'],'chart-column'),
        quickChart('line',['折线图','Line chart'],'chart-line'),
        quickChart('pie',['饼图','Pie chart'],'chart-pie'),
        quickChart('scatter',['散点图','Scatter chart'],'chart-scatter'),
        quickChart('bar',['插入图表','Insert chart'],'chart-column',true),
        tools.form(['按公式插入图表', 'Insert chart by formula'], 'chart-column', [
        field('type', ['图表类型', 'Chart type'], 'bar', 'text', chartTypes), field('title', ['标题', 'Title']),
        field('categories', ['类别区域', 'Category range'], chartSource), field('values', ['数值区域', 'Value range'], chartSource),
        field('seriesName', ['系列名称', 'Series name']), field('legend', ['显示图例', 'Show legend'], 'no', 'text', yesNo),
      ], sheetId ? values => command('addChart', { name: values.title || 'Chart', title: values.title, chartType: values.type,
        categoriesFormula: values.categories, valuesFormula: values.values, seriesName: values.seriesName, legend: values.legend === 'yes', anchor }) : undefined,'position'),
      tools.action(['生成图表看板','Create chart dashboard'],'layout-dashboard',control => {
        const selection = selected();
        if (!selection) return;
        const dashboardRange=!selection.range.includes(':')&&tableArea||selection.range;
        let capture:HTMLInputElement|undefined;
        let pending:Promise<HTMLCanvasElement>|undefined;
        tools.app.form(control.getBoundingClientRect(), [
          { id: 'name', label: tools.label(['看板工作表名称','Dashboard sheet name']), value: tools.label(['图表看板','Chart dashboard']) },
          { id: 'range', label: tools.label(['来源区域（首行为标题，首列为类别）','Source range (headers first, categories in first column)']), value: dashboardRange },
          { id: 'chartType', label: tools.label(['图表类型','Chart type']), options: chartTypes.filter(([type]) => type === 'bar' || type === 'line')
            .map(([value, caption]) => ({ value, label: tools.label(caption) })) },
          {id:'capture',label:tools.label(['生成旧版兼容快照','Include a compatibility snapshot']),type:'checkbox',decorateInput:box=>{
            capture=box;
            box.checked=true;
            const wrap=document.createElement('div'),sample=document.createElement('div');
            sample.className='sheet-dashboard-preview';
            wrap.append(box,element('p','',tools.label(['将在新工作表中创建仪表盘。','Create the dashboard on a new worksheet.'])),sample);
            let serial=0;
            queueMicrotask(()=>{
              const form=box.form;
              if(!form)return;
              const refresh=()=>{
                const current=++serial;
                const range=itemAt(form.querySelectorAll('input'), 1).value,type=form.querySelector('select')?.value??'';
                sample.replaceChildren();
                pending=undefined;
                if(!box.checked)return;
                const job=dashboardSnapshot(selection.sheet,range,type,q=>view.sheetData('grid',q),object(palette.theme));
                pending=job;
                void job.then(canvas=>{if(current===serial)sample.append(canvas)},(err: unknown)=>{if(current===serial)sample.textContent=String(err)});
              };
              form.oninput=refresh;
              refresh();
            });
            return wrap;
          }},
        ], async ({name,range,chartType})=>{
          const snapshot=capture?.checked?await pending:undefined;
          await tools.dispatch({ kind:'workbook.createChartDashboard', sheetId:selection.sheet, name:name??'',range:range??selection.range,chartType:chartType==='line'?'line':'bar',
            ...(snapshot?{snapshot:snapshot.toDataURL('image/png').slice('data:image/png;base64,'.length)}:{}) });
        },tools.label(['创建','Create']));
      }, { disabled: !target || structureLocked || (target.ranges?.length ?? 1) > 1 }),
      tools.command(['刷新当前工作表图表','Refresh worksheet charts'],'refresh-cw',canRefreshCharts ? command('refreshWorksheetCharts', {}) : undefined),
      tools.form(['股价图', 'Stock chart'], 'chart-candlestick', [field('title', ['标题', 'Title']),
        field('dates', ['日期区域', 'Date range'], chartSource), field('high', ['最高价区域', 'High range'], chartSource),
        field('low', ['最低价区域', 'Low range'], chartSource), field('close', ['收盘价区域', 'Close range'], chartSource),
      ], sheetId ? values => command('addChart', { name: values.title || 'Stock chart', title: values.title, chartType: 'stock',
        seriesName: tools.label(['最高价', 'High']), categoriesFormula: values.dates, valuesFormula: values.high,
        extraSeries: [{ name: tools.label(['最低价', 'Low']), valuesFormula: values.low },
          { name: tools.label(['收盘价', 'Close']), valuesFormula: values.close }], anchor }) : undefined),
      tools.form(['组合图', 'Combo chart'], 'chart-combo', [field('title', ['标题', 'Title']),
        field('categories', ['类别区域', 'Category range'], chartSource), field('bar', ['柱形数值区域', 'Column range'], chartSource),
        field('line', ['折线数值区域', 'Line range'], chartSource),
        field('barName', ['柱形系列', 'Column series'], tools.label(['柱形', 'Column'])),
        field('lineName', ['折线系列', 'Line series'], tools.label(['折线', 'Line'])),
      ], sheetId ? values => command('addChart', { name: values.title || 'Combo chart', title: values.title, chartType: 'combo',
        categoriesFormula: values.categories, valuesFormula: values.bar, seriesName: values.barName,
        extraSeries: [{ name: values.lineName, valuesFormula: values.line }], legend: true, anchor }) : undefined)),
      tools.group(['迷你图', 'Sparklines'],sparklineTool(tools,selected,sparklineTypes,!sheetId||sheetProtected)),
      tools.group(['超链接','Hyperlink'],
      tools.action(['链接','Link'],'link',control=>{
        const selection=selected();
        if (selection) editSheetHyperlink(tools,control.getBoundingClientRect(),selection.sheet,selection.cell,selection.hyperlink,selection,sheets);
      },{disabled:!sheetId || sheetProtected})),
      tools.group(['公式和符号','Equations and symbols'],
        mathTool(tools,sheetId,cell,undefined,!sheetId||sheetProtected),
        symbolTool(tools,stringValue(style.fontFamily),formulaTools.symbol,!target || sheetProtected && style.locked!==false)),
      tools.group(['附件','Attachments'],files.attachment),
      tools.group(['表单控件','Form controls'],
        insertion.forms,
        tools.command(target?.cellControl ? ['移除单元格复选框','Remove in-cell checkbox'] : ['单元格复选框','In-cell checkbox'],'square-check',
          target && target.writable && singleSortTarget && target.cell===target.range && !sheetProtected
            ? command('setCellCheckbox',{cell:target.cell,...(target.cellControl?{remove:true}:{})}) : undefined),
        tools.action(['插入复选框','Insert checkbox'],'square-check',control => {
        const selection = selected();
        if (!selection) return;
        tools.app.form(control.getBoundingClientRect(),[
          {id:'name',label:tools.label(['标签','Label']),value:tools.label(['复选框','Check box'])},
        ],values => tools.dispatch(command('addFormCheckbox',{sheetId:selection.sheet,cell:selection.cell,name:values.name??''})));
      },{disabled:!sheetId || sheetProtected})),
      tools.group(['照相机','Camera'],
      splitTool(tools.action(['照相机','Camera'],'camera',control=>{
        const selection=selected();
        if(selection)view.placeSheetCamera(selection,control);
      },{disabled:!singleSortTarget || sheetProtected}),
      tools.action(['指定照相机范围和位置','Camera range and placement'],'chevron-down',control=>{
        const selection=selected();
        if(!selection) return;
        tools.app.form(control.getBoundingClientRect(),[
          {id:'source',label:tools.label(['引用范围','Source range']),value:selection.range},
          {id:'name',label:tools.label(['名称','Name']),value:tools.label(['相机快照','Camera snapshot'])},
          {id:'to',label:tools.label(['放置位置','Place at']),value:sheetColumn(Math.min(16384,last.column+1))+first.row},
        ],({source,name,to})=>{
          const point=sheetAddress(to||'');
          if(!point || !to)throw new Error(tools.label(['请输入有效的放置位置','Choose a valid location']));
          return view.sheetCamera({...selection,...point,cell:to},source??'',name??'');
        });
      },{compact:true,disabled:!sheetId || sheetProtected})))),
    tools.tab('layout', ['页面', 'Page layout'],
      tools.group(['页面设置','Page setup'],
        tools.action(['打印预览','Print preview'],'printer',()=>formulaTools.viewMode('print')),
        tools.menu(['页边距','Margins'],'move',[
          marginOption(['常规','Normal'],margins(1,.75,.5)),marginOption(['窄','Narrow'],margins(.75,.25,.3)),
          marginOption(['宽','Wide'],margins(1,1,.5)),marginOption(['上次设置','Last custom setting'],previous),
          openSetup(['自定义页边距…','Custom margins…'],1),
        ]),
        tools.menu(['纸张方向','Orientation'],'rectangle-horizontal',[
          pageChoice(['纵向','Portrait'],printCommand({pageSetup:{orientation:'portrait'}}),loadedSize.width<=loadedSize.height),
          pageChoice(['横向','Landscape'],printCommand({pageSetup:{orientation:'landscape'}}),loadedSize.width>loadedSize.height),
        ]),
        tools.action(['纸张大小','Paper size'],'files',()=>showPage(0)),
        tools.menu(['打印区域','Print area'],'scan',[
          tools.item(['设置打印区域','Set print area'],sheetId?printName('Print_Area',areas.join(',')):undefined),
          tools.item(['取消打印区域','Clear print area'],sheet.printArea?printName('Print_Area'):undefined),
        ]),
        scaleButton,
        tools.menu(['分页符','Breaks'],'separator-horizontal',()=>[
          tools.item(['插入分页符','Insert page break'],combinedBreak(false)),
          tools.item(['删除分页符','Remove page break'],combinedBreak(true)),
          tools.item(['重置所有分页符','Reset all page breaks'],manualBreaks?printCommand({rowBreaks:null,columnBreaks:null}):undefined),
        ],false,'position'),
        tools.action(['打印标题','Print titles'],'rows-3',()=>showPage(3)),
        tools.action(['页眉和页脚','Header and footer'],'panel-top',()=>showPage(2)),
        pageDialog()),
      tools.group(['打印选项','Print options'],
        tools.menu(['分页和区域选项','Break and print area options'],'separator-horizontal',()=>[
          tools.item(['插入行分页符','Insert row page break'],breakAt('row')),
          tools.item(['插入列分页符','Insert column page break'],breakAt('column')),
          tools.item(['移除行分页符','Remove row page break'],breakAt('row',true)),
          tools.item(['移除列分页符','Remove column page break'],breakAt('column',true)),
          tools.item(['添加到打印区域','Add to print area'],existingAreas.length&&additional.length?
            printName('Print_Area',[...existingAreas,...additional].join(',')):undefined),
          {label:tools.label(['纸张预设','Paper presets']),run:()=>{},children:[
          ...(loadedSize.custom?[{label:tools.label(['自定义纸型','Custom size']),disabled:true,checked:true,run:()=>{}}]:!loadedPaper?[{label:tools.label(['已载入纸型 #','Loaded size #'])+paperId,disabled:true,checked:true,run:()=>{}}]:[]),
          ...worksheetPaperSizes.map(([id,name])=>pageChoice([name,name],printCommand({pageSetup:{paperSize:id,paperWidth:null,paperHeight:null}}),!loadedSize.custom&&id===paperId)),
          openSetup(['其他纸张大小…','More paper sizes…']),
          ]},
        ],true,'position'),
        tools.menu(['打印顺序','Page order'],'move',[
          pageChoice(['先纵向后横向','Down then over'],printCommand({pageSetup:{pageOrder:'downThenOver'}}),pageSetup.pageOrder!=='overThenDown'),
          pageChoice(['先横向后纵向','Over then down'],printCommand({pageSetup:{pageOrder:'overThenDown'}}),pageSetup.pageOrder==='overThenDown'),
        ],true),tools.rows(
        [tools.command(['打印网格线','Print gridlines'],'grid-2x2',printCommand({printOptions:{gridLines:!printOptions.gridLines}}),{pressed:!!printOptions.gridLines,compact:true})],
        [tools.command(['打印行号列标','Print row and column headings'],'table-properties',printCommand({printOptions:{headings:!printOptions.headings}}),{pressed:!!printOptions.headings,compact:true})])),
      tools.group(['工作表视图','Worksheet view'],
        tools.action(['分页预览','Page break preview'],'separator-horizontal',()=>formulaTools.viewMode('breaks')),
        tools.action(['显示分页符','Show page breaks'],'between-horizontal-start',a=>{formulaTools.viewMode('lines');a.setAttribute('aria-pressed',String(formulaTools.showLines()))},
          {pressed:formulaTools.showLines(),...optionalField('disabled', formulaTools.drawingGrid()?.hasAttribute('data-page-preview'))})),
      tools.group(['主题','Themes'],themes),
      tools.group(['背景','Background'],tools.action(['背景图片','Sheet background image'],'image',
        control=>view.file(['选择工作表背景图','Choose worksheet background image'],control,['png','jpg','jpeg','gif'],
          data=>tools.dispatch(command('setBackgroundImage',{image:{mimeType:data.mime,dataBase64:data.base64}}))),
        {disabled:!sheetId || sheetProtected}),
        tools.command(['移除工作表背景图','Remove sheet background image'],'image-off',
          sheetId && !sheetProtected && sheet.backgroundResourceId ? command('setBackgroundImage',{image:null}) : undefined),localPanels.watermark(),splitTool(localPanels.beautify(),localPanels.beautify(true)))),
    tools.tab('formulas', ['公式', 'Formulas'],
      tools.group(['函数', 'Functions'], tools.action(['插入函数', 'Insert function'], 'function-square',()=>formulaTools.insert(),
        {disabled:!sheetId}),splitTool(autoSum(),aggregate(false)),
        tools.menu(['常用','Common'],'star',()=>[
          ...commonFunctions().map(name=>({label:name,run:()=>formulaTools.insert('recent',name)})),
          {label:tools.label(['插入函数…','Insert function…']),run:()=>formulaTools.insert(),separated:true},
        ],false,'position'),
        ...library.slice(0,6).map(([id,title],i)=>tools.menu([title,id],itemAt(['coins','git-branch','type','clock','search','calculator'], i),
          ()=>functionMenu(id),false,'position')),
        tools.menu(['其他函数','More functions'],'library',()=>library.slice(6,9).map(([id,title])=>({
          label:tools.label([title,id]),run:()=>{},children:functionMenu(id),disabled:!sheetId
        })),false,'position'),tools.menu(['便捷公式','Formula helper'],'function-square',assisted),templates()),
      tools.group(['名称与计算', 'Names and calculation'],
      tools.action(['使用名称','Use a name'],'tag',formulaTools.names,
        {disabled:!sheetId||!formulaTools.drawingGrid()?.hasAttribute('data-name-paste')}),
      tools.action(['名称管理器','Name manager'],'tags',anchor => {
        openSheetNames(tools.app,anchor,sheets,escaped+rangePair.map(abs).join(':'),definedNames,fields=>tools.dispatch(fields),formulaTools.read);
      }),
      tools.action(['根据所选内容创建名称','Create names from selection'],'tags',anchor=>{
        const value=selected();
        if(!sheetId||!value||value.sheet!==sheetId)return;
        createNamesFromLabels(tools.app,anchor,value.range,sheetId,escaped,
          [...definedNames().filter(n=>!n.scopeSheetId).map(n=>stringValue(n.name)),...sheets.flatMap(s=>records(s.tables).map(t=>stringValue(t.displayName)))],
          formulaTools.read,fields=>tools.dispatch(fields));
      },{disabled:!sheetId}),
      tools.form(['定义名称', 'Define name'], 'tag', [field('name', ['名称', 'Name']), field('range', ['引用位置', 'Refers to'], escaped + rangePair.map(abs).join(':'))],
        sheetId ? values => ({ kind: 'workbook.upsertDefinedName', name: values.name, formula: values.range }) : undefined),
      tools.form(['迭代计算','Iterative calculation'],'repeat',[
        field('iterate',['启用循环计算','Enable iteration'],calculation.iterate===true?'yes':'no','text',yesNo),
        field('count',['最大迭代次数','Maximum iterations'],String(calculation.iterationCount ?? 100),'number'),
        field('delta',['最大变化量','Maximum change'],String(calculation.iterationDelta ?? 0.001),'number'),
      ],values=>{
        const iterationCount=Number(values.count),iterationDelta=Number(values.delta);
        if(!Number.isSafeInteger(iterationCount)||iterationCount<1||!Number.isFinite(iterationDelta)||iterationDelta<=0)
          throw new Error(tools.label(['请输入有效的迭代次数和最大变化量','Enter a valid iteration count and maximum change']));
        return {kind:'workbook.setCalculation',iterate:values.iterate==='yes',iterationCount,iterationDelta};
      }),
      tools.select(['计算方式', 'Calculation mode'], stringValue(calculation.mode) || 'auto', [
        ['auto', ['自动', 'Automatic']], ['manual', ['手动', 'Manual']],
        ['autoNoTable', ['除模拟运算表外自动', 'Automatic except data tables']],
      ], mode => (mode==='auto'||mode==='autoNoTable'||mode==='manual') && dispatch({ kind: 'workbook.setCalculation', mode })),
      tools.rows([tools.command(['计算工作簿', 'Recalculate workbook'], 'calculator', { kind: 'workbook.recalculate' })],
        [tools.command(['计算工作表', 'Calculate current sheet'], 'refresh-cw', sheetId ? { kind: 'sheet.recalculate', sheetId } : undefined)]),
      tools.select(['引用样式','Reference style'],stringValue(calculation.referenceMode) || 'A1',[
        ['A1',['A1','A1']], ['R1C1',['R1C1','R1C1']],
      ], referenceMode=>(referenceMode==='A1'||referenceMode==='R1C1')&&dispatch({kind:'workbook.setCalculation',referenceMode})),
      tools.action(['实时数据连接','Real-time data connection'],'activity', anchor => view.sheetRtd(anchor)),
      tools.command(['显示公式', 'Show formulas'], 'function-square', changeView({ showFormulas: !viewState.showFormulas }), { pressed: Boolean(viewState.showFormulas) })),
      tools.group(['公式审核', 'Formula auditing'],
        launchTool('formulaSteps',['公式求值','Evaluate formula'],'list-ordered'),
        launchTool('formulaGroup',['编辑公式组','Edit formula group'],'function-square'),
        splitTool(tools.action(['追踪引用单元格', 'Trace precedents'], 'arrow-left-to-line', anchor => audit('precedents', anchor), { disabled: !sheetId }),
          tools.action(['引用位置列表','Precedent list'],'chevron-down',anchor=>audit('precedents',anchor,true),{disabled:!sheetId,compact:true})),
        splitTool(tools.action(['追踪从属单元格', 'Trace dependents'], 'arrow-right-to-line', anchor => audit('dependents', anchor), { disabled: !sheetId }),
          tools.action(['从属公式列表','Dependent list'],'chevron-down',anchor=>audit('dependents',anchor,true),{disabled:!sheetId,compact:true})),
        splitTool(tools.action(['错误检查','Error checking'],'circle-alert',anchor=>audit('errors',anchor),{disabled:!sheetId}),
          tools.action(['错误检查选项','Error checking options'],'chevron-down',anchor=>{
            const target=selected(),bounds=anchor.getBoundingClientRect();
            if(!target)return;
            tools.app.act(async()=>{
              const data=await formulaTools.read({view:'formulaAudit',direction:'errors',sheet:target.sheet,cell:target.cell});
              if(target.sheet!==selected()?.sheet||target.cell!==selected()?.cell)return;
              const cycles=records(data.targets).filter(item=>object(item.calculationIssue).code==='CIRCULAR');
              tools.app.popups.menu(bounds,[
                {label:tools.label(['错误检查','Error checking']),run:()=>audit('errors',anchor)},
                {label:tools.label(['循环引用','Circular references']),disabled:!cycles.length,run:()=>{},
                  children:cycles.map(item=>({label:item.name+'!'+item.start,disabled:item.visible===false,
                    run:()=>formulaTools.locate(stringValue(item.sheetId),stringValue(item.start))}))},
              ]);
            });
          },{disabled:!sheetId,compact:true})),
        tools.action(['转换公式为固定数值','Freeze numeric formulas'],'hash',anchor=>{
          const selection=selected();
          if (selection) dataTool('freezeFormula',anchor,selection);
        },{disabled:!target}),
        splitTool(tools.action(['清除公式追踪', 'Clear tracing'], 'eraser', anchor => audit('clear', anchor), { disabled: !hasTrace }),
          tools.menu(['清除箭头','Remove arrows'],'chevron-down',[
            {label:tools.label(['移去所有箭头','Remove all arrows']),run:()=>audit('clear',view.pageTools)},
            {label:tools.label(['移去引用箭头','Remove precedent arrows']),run:()=>audit('clearPrecedents',view.pageTools)},
            {label:tools.label(['移去从属箭头','Remove dependent arrows']),run:()=>audit('clearDependents',view.pageTools)}
          ],true,'position')))),
    tools.tab('data', ['数据', 'Data'],
      tools.group(['分析','Analyze'],tools.primary(launchTool('pivot',['数据透视表','PivotTable'],'table-properties'))),
      tools.group(['排序与筛选', 'Sort and filter'],toggleFilter(true),filterState(),sortSplit(true)),
      tools.group(['数据工具', 'Data tools'],
      tools.menu(['重复项','Duplicates'],'copy',duplicateTools.menu),
      localPanels.lookup(),textColumns(),
      dataSplit(tools.action(['有效性','Data validation'], 'list-checks', anchor => {
        const selection=selected();
        if(selection)editDataValidation(anchor,selection);
      },{disabled:!sheetId||sheetProtected}),tools.menu(['有效性选项','Data validation options'],'chevron-down',[
        {label:tools.label(['有效性','Data validation']),icon:'list-checks',disabled:sheetProtected,run:()=>{
          const selection=selected();if(selection)editDataValidation(document.body,selection);
        }},
        {label:tools.label(['圈释无效数据','Circle invalid data']),icon:'circle-alert',run:()=>{
          const selection=selected();if(selection)editDataValidation(document.body,selection,'circle');
        }},
        {label:tools.label(['清除验证标识圈','Clear validation circles']),icon:'circle-off',run:()=>{
          const selection=selected();if(selection)editDataValidation(document.body,selection,'clearCircles');
        }},
      ])),directionFill(),
        launchTool('smartFill',['智能填充','Smart fill'],'sparkles'),
      tools.action(['下拉列表','Drop-down list'],'list',anchor=>{
        const selection=selected();
        if(selection)editDataValidation(anchor,selection,true);
      },{disabled:!sheetId || sheetProtected}),),
      tools.group(['获取数据','Get Data'],...books.sourceTools(anchor=>{
        const selection=selected();
        if(selection)openSheetCsvImport(view,anchor,selection,sheets.map(item=>stringValue(item.name)),structureLocked,dateSystem);
      },pictureOcr),books.editLinks()),
      tools.group(['整理记录','Organize records'],
      launchTool('remove', ['删除重复项', 'Remove duplicates'], 'list-filter'),
      launchTool('inspect', ['检查重复值', 'Inspect duplicate values'], 'scan-search'),
      launchTool('records', ['录入记录单', 'Data form'], 'clipboard'),
      launchTool('consolidate', ['合并计算', 'Consolidate'], 'table-2'),
      rangeTools.compare({label:tools.label(['跨区域对比…','Compare ranges…']),run:()=>{if(target)dataTool('compareRanges',formulaTools.drawingGrid()??view.pageTools,target)}}),
      launchTool('appendSheets',['按行追加工作表','Append worksheet rows'],'rows-3'),
      launchTool('cleanup', ['清理预览', 'Cleanup preview'], 'eraser')),
      tools.group(['表单', 'Forms'],tools.action(['查看表单来料','View form responses'],'clipboard-list',anchor=>{
        const selection=selected();
        if (selection) openSheetSurveyIntake(view,anchor,selection);
      },{disabled:!target})),
      tools.group(['工作表整理','Worksheets'],tools.action(['拆分与合并','Split and combine'],'combine',anchor=>
        tools.app.popups.menu(anchor,[...books.outputs(anchor),matchTables]),{disabled:!target}),books.split(),books.merge(),tools.action(['分拆工作表','Split worksheet'],'table-properties',anchor=>{
        const selection=selected();
        if (selection) dataTool('splitWorksheet',anchor,selection);
      },{disabled:!target || structureLocked || (target.ranges?.length ?? 1)>1})),
      tools.group(['分组','Outline'],tools.primary(subtotal),tools.primary(groupSelection),
        dataSplit(ungroupSelection,outlineMenu),tools.rows([outlineDetail(false)],[outlineDetail(true)])),
      tools.group(['导入', 'Import'], tools.action(['导入文本或 CSV','Import text or CSV'],'file-input',anchor => {
        const selection = selected();
        if (selection) openSheetCsvImport(view,anchor,selection,sheets.map(item => stringValue(item.name)),structureLocked,dateSystem);
      },{ disabled:!target })),
      tools.group(['模拟分析','What-if analysis'],whatIf,launchTool('whatIfScenario',['方案管理器','Scenario manager'],'list-checks'),
        tableWhatIf,
        launchTool('whatIfSeek',['单变量求解','Goal Seek'],'target'),launchTool('solver',['规划求解','Solver'],'sliders-horizontal')),
      tools.group(['其他筛选方式','Other filter options'],
      tools.action(['按所选区域排序','Sort selected range'],'arrow-down-up',anchor=>sort(anchor,'range'),{disabled:!canSort}),
      tools.action(['多列排序','Multilevel sort'],'list-ordered', anchor => sort(anchor,'levels'), { disabled: !canSort }),
      tools.form(['按颜色排序','Sort by color'],'palette',[filterScope,filterColumn,
        field('color',['颜色','Color'],'#ffff00','color'),
        field('source',['颜色类型','Color type'],'cellColor','text',[['cellColor',['填充色','Cell fill']],['fontColor',['字体色','Font color']]]),
        field('order',['位置','Position'],'ascending','text',[['ascending',['置顶','On top']],['descending',['置底','On bottom']]])],
        singleSortTarget?values=>command('sortRange',{range:values.range,hasHeader:true,
          ...(table && values.range===filterRef?{tableId:stringValue(table.id)}:{}),
          keys:[{column:Number(values.column),order:values.order==='descending'?'descending':'ascending',sortBy:values.source==='fontColor'?'fontColor':'cellColor',color:values.color}]}):undefined),
      tools.form(['按颜色筛选','Filter by color'],'paint-bucket',[filterScope,filterColumn,
        field('color',['颜色','Color'],'#FFFF00','color'),
        field('source',['颜色类型','Color type'],'fill','text', [['fill',['填充色','Cell fill']],['font',['字体色','Font color']]])],
        filterAllowed ? values => command('setAutoFilterColumn',{ reference:values.range,columnId:Number(values.column)-1,
          color:values.color,criteria:{kind:'color',cellColor:values.source==='fill'} }) : undefined),
      tools.form(['按值筛选', 'Filter by values'], 'filter', [filterScope, filterColumn, field('values', ['保留值（逗号分隔）', 'Keep values (comma-separated)'])],
        filterAllowed ? values => rangeCommand('filterRange', { range: values.range, column: Number(values.column), acceptedValues: values.values?.split(',').map(value => value.trim()), hasHeader: true }) : undefined),
      tools.form(['按数值区间筛选', 'Filter numeric range'], 'sliders-horizontal', [filterScope, filterColumn,
        field('minimum', ['最小值（含）', 'Minimum, inclusive'], '', 'number'),
        field('maximum', ['最大值（含）', 'Maximum, inclusive'], '', 'number')],
      filterAllowed ? values => command('setAutoFilterColumn', { reference: values.range, columnId: Number(values.column) - 1,
        criteria: numericFilterCriteria(values.minimum, values.maximum) }) : undefined)),
      tools.group(['XML', 'XML'],tools.action(['XML 映射','XML mappings'],'file-code',anchor => openSheetXmlMaps(view,anchor)))),
    tools.tab('review', ['审阅', 'Review'],
      tools.group(['校对','Proofing'],
        tools.action(['校对','Proofing'],'book-check',anchor=>openProofTools(tools.app,anchor,all=>{
          const selection=selected();
          if(selection)dataTool('spelling',anchor,all?omitUndefined({...selection,ranges:undefined,range:'A1:XFD1048576'}):selection);
        }),{disabled:!sheetId||!window.mokrew?.checkSpelling}),spelling()),
      tools.group(['共享','Share'],tools.action(['分享单元格范围','Share cell range'],'share-2',anchor=>{
        const selection=selected();
        if (selection) openSheetRangeSharing(view,anchor,selection,sheets);
      },{disabled:!target})),
      tools.group(['修订', 'Revisions'], tools.action(['工作簿修订历史', 'Workbook revision history'], 'history',
        anchor => revisionHistory?.(anchor), { disabled: !revisionHistory })),
      tools.group(['批注', 'Comments'],
        rootMessage ? reviewAction(['编辑批注','Edit comment'],'pencil','editThread',!canAnnotate||activeThread?.done===true)
          : reviewAction(currentNote?['编辑批注','Edit comment']:['新建批注','New comment'],
            currentNote?'pencil':'message-square-plus','newNote',!canAnnotate),
        deleteAnnotation(),
        reviewAction(['上一条','Previous comment'],'arrow-left','previous',!annotations.available),
        reviewAction(['下一条','Next comment'],'arrow-right','next',!annotations.available),
        tools.menu(['重置','Reset comments'],'move',[
          tools.item(['重置当前批注','Reset current comment'],currentBox&&canLayout?
            command('setCommentLayout',{cell,...optionalField('noteId',typeof currentBox.id==='string'?currentBox.id:undefined),reset:true}):undefined),
          tools.item(['重置所有批注','Reset all comments'],layoutBatch(true)),
        ],false,'position'),
        tools.menu(['显示','Show comments'],'message-square',[
          {...tools.item(['显示/隐藏批注','Show/hide comment'],currentBox&&canLayout?
            command('setCommentLayout',{cell,...optionalField('noteId',typeof currentBox.id==='string'?currentBox.id:undefined),visible:!currentBox.visible}):undefined),
            checked:!!currentBox?.visible,toggle:true},
          boxes.length ? {...tools.item(['显示所有批注','Show all comments'],layoutBatch(false)),checked:allVisible,toggle:true}
            : {label:tools.label(['显示所有批注','Show all comments']),get checked(){return formulaTools.reviewVisibility()},toggle:true,
            disabled:!annotations.available,run:()=>{formulaTools.reviewVisibility(true)}},
        ],false,'position'),
        reviewAction(['批注对话','Comment threads'],'messages-square','view',!sheetId)),
      tools.group(['保护', 'Protection'],
        tools.action(workbookProtection.final?['仍然编辑','Edit anyway']:['标记为最终状态','Mark as final'],'file-check',a=>{
          const final=!workbookProtection.final;
          tools.app.form(a,[{id:'notice',label:tools.label(final?['定稿将停用编辑。保存后生效，可通过“仍然编辑”取消。','Editing will be disabled until you choose Edit anyway. Save to keep the change.']:
            ['取消定稿将恢复编辑。','Editing will be restored.']),options:[{value:'local',label:tools.label(['仅当前工作簿，不更改保护或密码','This workbook only. Protection is unchanged.'])}]}],
          ()=>tools.dispatch({kind:'workbook.setFinal',final}),tools.label(final?['确认定稿','Mark as final']:['仍然编辑','Edit anyway']));
        },{pressed:workbookProtection.final===true}),
        lockCell(),
        tools.action(['管理允许编辑区域','Manage editable ranges'],'list-checks',anchor=>editRanges(anchor,true),
          {disabled:!sheetId}),
        protectionAction(view,sheetId,workbookProtection,true,false),
        protectionAction(view,sheetId,workbookProtection,true,true),
        protectionAction(view,sheetId,sheetProtection,false,false),
        protectionAction(view,sheetId,sheetProtection,false,true),
        tools.action(['允许编辑区域','Allow edit ranges'],'square-dashed',anchor=>editRanges(anchor),
          {disabled:!sheetId||sheetProtected})),
      tools.group(['简繁转换','Chinese conversion'],rangeTools.convertChinese(false),rangeTools.convertChinese(true))),
    tools.tab('view', ['视图', 'View'], tools.group(['工作表视图', 'Worksheet view'], view.pageTools,pageDialog()),
      ...(!checks?[tools.group(['显示','Show'],...viewChecks)]:[]),
      tools.group(['窗格', 'Panes'], freeze(), split),tools.group(['窗口','Window'],...windowTools(view))),
    tools.tab('tools',['工具','Tools'],
      tools.group(['表格工具','Worksheet tools'],
        tools.primary(tools.action(['数据查询','Data queries'],'database',books.queryEditor,{disabled:!target})),
        tools.primary(splitTables),tools.primary(mergeTables),tools.primary(localPanels.beautify()),
        tools.primary(tools.menu(['便捷公式','Formula helper'],'function-square',assisted,false,'element',{alias:['公式助手','Formula assistant']}))),
      tools.group(['文档','Document'],taskPanes.properties),
      tools.group(['图片处理','Image tools'],
        tools.menu(['图片识别','Picture recognition'],'scan-text',pictureOcr),
        tools.menu(['批量插图','Insert pictures'],'image-plus',pictureImports),pictureEditMenu(),
        tools.menu(['图片导出','Export images'],'image',pictureExport.menus)),
      tools.group(['单元格工具','Cell tools'],
        tools.menu(['文本处理','Text tools'],'type',[advancedSplit,...rangeTools.textMenus]),
        tools.menu(['批量编辑','Batch edit'],'table-2',[...copyTools,fileLinks,diagonalHeader,...annotationActions,blankRows,objectRemoval]),
        tools.menu(['批量填充','Batch fill'],'list-ordered',rangeTools.fillTools)),
      tools.group(['工作表整理','Organize worksheets'],outputs,tools.menu(['文件转换','Convert files'],'file-text',[sheetPdfImport(view),sheetCompressCopy(tools,formulaTools.read)]),tools.menu(['工作表管理','Manage worksheets'],'table-properties',organization),books.merge(),
        launchTool('appendSheets',['按行追加工作表','Append worksheet rows'],'rows-3'),launchTool('consolidate',['合并计算','Consolidate'],'table-2')),
      tools.group(['数据处理','Data tools'],launchTool('smartFill',['智能填充','Smart fill'],'sparkles'),
        launchTool('compareRanges',['数据对比','Compare data'],'columns-2'),
        launchTool('cleanup',['清理预览','Cleanup preview'],'eraser'),launchTool('split',['分列','Text to columns'],'columns-2')),
      tools.group(['本地工具','Local tools'],launchTool('records',['录入记录单','Data form'],'clipboard'),
        launchTool('spelling',['拼写检查','Spelling'],'spell-check'),tools.action(['XML 映射','XML mappings'],'file-code',anchor=>openSheetXmlMaps(view,anchor)))),
  ];
  // Defer secondary precision forms until after the primary insertion groups.
  const insert=tabs.find(tab=>tab.id==='insert');
  if (!insert) throw new Error('Missing XLSX insert tab');
  const secondary=new Set(['PivotTable details','Pivot fields and layout','Pivot field filter','Insert PivotTable slicer',
    'Picture in cell','Floating picture','Insert shape','Insert text box','Insert WordArt','Insert chart by formula',
    'Refresh worksheet charts','Stock chart','Combo chart']);
  const advanced:HTMLElement[]=[];
  for(const group of insert.groups){
    group.controls=group.controls.filter(control=>{
      if(!secondary.has(control.dataset.officeCommandId??''))return true;
      advanced.push(control);return false;
    });
  }
  insert.groups.push(tools.group(['其他插入选项','More insertion options'],...advanced));
  const home=itemAt(tabs, 0);
  // Reserve group buttons before expanding the clipboard and font controls.
  // On very narrow windows the general overflow menu takes over.
  home.expandedGroups = width => width >= 1240 ? 7 : width >= 990 ? 3 : width >= 720 ? 2 : undefined;
  const homeGroups = [
    ['clipboard','clipboard-paste'], ['font','type'], ['alignment','align-center'], ['numbers','file-digit'],
    ['cells','grid-2x2'], ['styles','paintbrush'], ['data','sigma'], ['sheets','table-properties'], ['edit','pencil'],
  ] as const;
  const headings: Record<string, string> = {alignment:'对齐方式', numbers:'数字格式', data:'数据处理'};
  for (const [index, [key, glyph]] of homeGroups.entries()) {
    const group = itemAt(home.groups, index);
    group.key = key;
    group.compactIcon = glyph;
    if (tools.app.language.startsWith('zh') && headings[key]) group.heading = headings[key];
  }
  // Keep full command titles for tooltips, search and assistive technology.
  if (tools.app.language.startsWith('zh')) {
    const abbreviations: Record<string,string> = {AutoSum:'求和', AutoFilter:'筛选', 'Freeze panes':'冻结',
      'Merge cells':'合并', 'Wrap text':'换行'};
    for (const group of home.groups) for (const node of group.controls) {
      for (const label of node.querySelectorAll<HTMLElement>('.office-action-label')) {
        const short = abbreviations[label.parentElement?.dataset.officeCommandId??''];
        if (short) label.textContent = short;
      }
    }
  }
  const brush=itemAt(home.groups, 0).controls.find(node=>node.getAttribute('aria-label')===tools.label(['格式刷','Format painter']));
  if(brush){
    brush.dataset.painter=painter.mode||'off';
    brush.dataset.hint=tools.label(painter.mode==='persistent'?['持续格式刷 · Esc 退出','Continuous painter · Esc to exit']:
      painter.mode?['单次格式刷','Paint once']:['格式刷 · 双击连续使用','Format painter · Double click to repeat']);
  }
  // The first click can rebuild the ribbon before the second click reaches the same position.
  brush?.addEventListener('click',event=>{
    if (event.detail!==2 || !brush.isConnected) return;
    event.stopImmediatePropagation();
    const source=selected();
    if (source && painter.mode!=='persistent') painter.toggle(source,true);
  },{capture:true});
  for (const [index,tab,caption] of [
    [1,'font',['字体详细设置','Font settings']],[2,'alignment',['对齐详细设置','Alignment settings']],
    [3,'number',['数字详细设置','Number settings']],
  ] as const) {
    itemAt(home.groups, index).launcher=tools.action(caption,'arrow-down-right',anchor=>{
      const selection=selected();
      if (selection) editCellFormat(anchor,selection,tab);
    },{disabled:!styleCommand({}),compact:true});
  }
  if (inPivot&&target) {
    const pa=pivotActions(tools,sheet,target,formulaTools,sheets);
    const details=launchTool('pivotDetails',['显示明细','Show details'],'list-tree');
    if(!pa.value)details.disabled=true;
    tabs.push({...tools.tab('pivot',['透视表分析','Pivot analysis'],pa.reportGroup,pa.fieldGroup,pa.dataGroup,pa.reportActions,tools.group(['字段','Fields'],
      pivotChart(true), launchTool('pivotDock',['字段列表','Field list'],'list'),
      launchTool('pivotFields',['字段布局','Field layout'],'settings'),
      launchTool('pivotFieldFilter',['透视字段筛选','Pivot field filter'],'filter'),
      details,
      launchTool('pivotSlicer',['插入切片器','Insert slicer'],'sliders-horizontal')),pa.show),contextual:true});
    tabs.push({...tools.tab('pivotDesign',['透视表设计','Pivot design'],pa.layout,pa.styles,
    tools.group(['布局与样式','Layout and styles'],launchTool('pivotDesign',['报表布局与样式','Report layout and styles'],'table-properties'),
      launchTool('pivotDock',['值字段设置','Value field settings'],'sigma'))),contextual:true});
  }
  if (table && !sheetProtected) {
    const headerShown = numeric(table.headerRowCount) > 0;
    const totalsShown = numeric(table.totalsRowCount)>0;
    const {tableProperties,tableConvert}=tableEditControls({tools,sheet,sheets,table,definedNames,tableCommand,
      currentSheet:()=>selected()?.sheet,pick:formulaTools.pick,preview:formulaTools.previewSort});
    const tableStyle=object(table.style);
    const patchTable=(style:Fields)=>command('updateTable',{tableId:stringValue(table.id),style});
    const checked=(caption:Caption,active:boolean,run:(anchor:HTMLElement)=>void)=>{
      const control=tools.action(caption,'check',run);
      control.setAttribute('role','checkbox');
      control.setAttribute('aria-checked',String(active));
      control.classList.add('sheet-table-check');
      return control;
    };
    const option=(key:string,label:Caption)=>checked(label,tableStyle[key]===true,()=>dispatch(patchTable({[key]:!tableStyle[key]})));
    const header=checked(['标题行','Header row'],headerShown,anchor=>toggleTableHeader(anchor,table));
    const total=checked(['汇总行','Total row'],totalsShown,()=>toggleTableTotals(table));
    const styleOptions=tools.rows([header,total,option('showRowStripes',['镶边行','Banded rows'])],
      [option('showFirstColumn',['第一列','First column']),option('showLastColumn',['最后一列','Last column']),
        option('showColumnStripes',['镶边列','Banded columns'])]);
    styleOptions.classList.add('sheet-table-options');
    const thumbnails=tableStyleTools(tools,tableStyle,tableColors,
      name=>view.sheetData('table-style-preview',{sheet:sheetId,tableId:stringValue(table.id),style:name}),
      name=>dispatch(patchTable({name})),localPanels.beautify());
    const slicer=tools.action(['插入表格切片器','Insert table slicer'],'list-filter',anchor=>{
      if(!sheetId)return;
      openTableSlicerInsertion(tools,anchor,sheetId,table,
        sheetColumn(Math.min(16384,(tableBounds?.end.column??1)+2))+(tableBounds?.start.row??1));
    },{disabled:!headerShown||!tableBounds||!records(table.columns).length});
    const analyze=tools.action(['一键生成透视表','Recommended PivotTables'],'table-properties',anchor=>{
      if(target)dataTool('tablePivot',anchor,{...target,range:tableArea,ranges:[tableArea]});
    },{disabled:!headerShown||!tableBounds||!target||structureLocked||records(table.columns).length<2});
    const remove=tools.action(['删除重复项','Remove duplicates'],'list-filter',duplicateTools.remove,{disabled:!target||target.writable===false});
    for(const control of [slicer,analyze])tools.primary(control).classList.add('sheet-table-main');
    const title=slicer.querySelector('.office-action-label');
      if(title)title.textContent=tools.label(['插入切片器','Insert slicer']);
    tabs.push({ ...tools.tab('table', ['表格工具', 'Table tools'],
      tableProperties,
      tools.group(['表格操作','Table actions'],tools.rows([remove],[tableConvert]),slicer,analyze),
      tools.group(['表格样式选项','Table style options'],styleOptions),
      tools.group(['表格样式','Table styles'],thumbnails),
      tools.group(['表格列', 'Table columns'],
        tools.form(['重命名当前列', 'Rename current column'], 'pencil', [field('name', ['列名', 'Column name'], stringValue(tableColumnInfo?.name))],
          values => tableCommand('rename-column', { column: tableColumn, name: values.name })),
        tools.form(['计算列公式', 'Calculated column formula'], 'function-square', [field('formula', ['公式', 'Formula'],
          editableXlsxFormula(stringValue(object(tableColumnInfo?.calculatedColumnFormula).text)))], values => tableCommand('column-formula',
          { column: tableColumn, formula: values.formula })))), contextual: true });
  }
  if (target) {
    const tab=sparklineTab(tools,sheet,target,sparklineTypes,sheetProtected,formulaTools.pick);
    if(tab)tabs.push(tab);
  }
  if (drawing?.slicer) {
    const source=object(drawing.slicer);
    const box=sheetDrawingBox(axes,object(drawing.anchor));
    const cm=(value:unknown,initial:number)=>String(Number((numeric(value)*2.54/96||initial).toFixed(2)));
    const slicerWidth=cm(box.width,5.07),slicerHeight=cm(box.height,6.22);
    tabs.push({...tools.tab('slicer',['切片器选项','Slicer options'],tools.group(['切片器设置','Slicer settings'],
      tools.action([stringValue(source.field)+' · '+stringValue(source.name),stringValue(source.field)+' · '+stringValue(source.name)],
        'table-properties',()=>{}, {disabled:true}),
      ...(!source.tableId?[tools.action(['报表连接','Report connections'],'link',anchor=>
        openReportConnections(tools,anchor,source,sheets),{disabled:sheetProtected})]:[]),
      tools.form(['切片器设置','Slicer settings'],'sliders-horizontal',[
        field('caption',['标题','Caption'],stringValue(source.caption)||stringValue(source.field)),
        field('show',['显示页眉','Show header'],source.showCaption===false?'no':'yes','text',yesNo),
        field('style',['切片器样式','Slicer style'],stringValue(source.style)||'SlicerStyleLight2','text',
          ['SlicerStyleLight1','SlicerStyleLight2','SlicerStyleLight3','SlicerStyleDark1','SlicerStyleDark2'].map(key=>[key,[key,key]])),
        field('columns',['列数','Columns'],String(numeric(source.columnCount)||1),'number'),
        field('height',['按钮高度（厘米）','Button height (cm)'],String(numeric(source.rowHeight)/360000||.63),'number'),
        field('buttonWidth',['按钮宽度（厘米）','Button width (cm)'],String(numeric(source.buttonWidth)/360000||4.55),'number'),
        field('objectHeight',['对象高度（厘米）','Object height (cm)'],slicerHeight,'number'),
        field('objectWidth',['对象宽度（厘米）','Object width (cm)'],slicerWidth,'number'),
        field('sort',['排序','Sort'],source.descending?'desc':'asc','text',[['asc',['升序','Ascending']],['desc',['降序','Descending']]]),
        field('missingMode',['无数据项','Missing data'],source.hideEmpty?'hide':stringValue(source.missingMode)||'showItemsWithNoData','text',[
          ['hide',['隐藏','Hide']],['showItemsWithNoData',['弱化','Dim']],['showItemsWithDataAtTop',['置后','Move to end']],['none',['正常显示','Show normally']]]),
      ],sheetProtected?undefined:values=>{
        const actions:SingleEdit[]=[command('editSlicer',{name:stringValue(source.name),caption:values.caption,columns:Number(values.columns),
          showCaption:values.show==='yes',style:values.style,descending:values.sort==='desc',buttonWidth:Number(values.buttonWidth),
          height:Number(values.height),missingMode:values.missingMode,cachePart:stringValue(source.cachePart)})];
        if(values.objectHeight!==slicerHeight||values.objectWidth!==slicerWidth)actions.push(command('setDrawingAnchor',{drawingId:drawing.id,
          anchor:{kind:'absolute',...box.start,width:Number(values.objectWidth)*96/2.54,height:Number(values.objectHeight)*96/2.54}}));
        return actions.length===1 ? itemAt(actions,0) : {kind:'document.batch',commands:actions};
      }))),contextual:true});
  }
  if (drawing?.id) {
    const currentAnchor = object(drawing.anchor);
    const from = object(currentAnchor.from);
    const id = drawing.id;
    const chart = object(drawing.chart);
    const plots = chart.format === 'classic' ? records(chart.plots) : [];
    const series = plots.flatMap(plot => records(plot.series));
    const main = plots[0];
    const type = main?.type === 'bar' && main.direction === 'bar' ? 'horizontalBar' : stringValue(main?.type);
    const changeType = !chart.pivotSource&&plots.length>=1&&plots.length<=2&&plots.every(p=>['bar','line','area','pie','radar','scatter','stock','of-pie','doughnut'].includes(String(p.type)));
    const axis = records(chart.axes).find(axis => ['date', 'category'].includes(stringValue(axis.type)));
    const trendSeries = plots.filter(plot => ['bar', 'line', 'area', 'scatter'].includes(stringValue(plot.type)) && plot.direction !== 'bar')
      .flatMap(plot => records(plot.series));
    const valueAxes = records(chart.axes).filter(axis => axis.type === 'value' && axis.hidden !== true);
    const cartesianPlots = plots.filter(plot => ['bar', 'line', 'area'].includes(stringValue(plot.type)) && plot.direction !== 'bar');
    const chartSeries = cartesianPlots.flatMap(plot => records(plot.series));
    const seriesOptions = (series: Fields[]): OfficeOption[] => series.map((item, index) => {
      const label = stringValue(item.name) || tools.label(['系列 ' + (index + 1), 'Series ' + (index + 1)]);
      return [String(numeric(item.index)), [label, label]];
    });
    const seriesField = (series: Fields[]) => field('series', ['数据系列', 'Series'], String(numeric(drawing.seriesIndex??series[0]?.index)), 'text', seriesOptions(series));
    const numberOrAuto = (value: string | undefined) => value?.trim() ? Number(value) : null;
    const legend = stringValue(object(chart.legend).position);
    const legendOption = ({ bottom: 'b', top: 't', left: 'l', right: 'r' })[legend] ?? 'none';
    const firstLabels = object(chartSeries[0]?.dataLabels);
    const priorError = records(chartSeries[0]?.errorBars).find(error => error.type === 'fixedVal' && error.direction === 'y');
    const nextChartSheetName=()=>{
      const stem='Chart';
      const names=new Set(sheets.map(item=>stringValue(item.name).toLowerCase()));
      let ordinal=1;
      while (names.has((stem+ordinal).toLowerCase())) ordinal++;
      return stem+ordinal;
    };
    const relocation=()=>tools.form(['移动图表','Move chart'],'move',[
        field('destination',['放置图表','Place chart'],sheetId??'new','text',[
          ['new',['新图表工作表','New chart sheet']],
          ...sheets.filter(s=>s.kind==='worksheet'&&!object(s.protection).sheet&&s.state!=='hidden'&&s.state!=='veryHidden')
            .map(s=>[String(s.id),[String(s.name),String(s.name)]] as const)]),
        {...field('name',['图表工作表名','Chart sheet name'],nextChartSheetName()),enabledWhen:{id:'destination',value:'new'}},
        field('cell',['已有表目标首格','Target cell on existing sheet'],sheetColumn(numeric(from.column)||2)+(numeric(from.row)||2)),
      ],sheetProtected || structureLocked ? undefined : values=>{
        if(values.destination==='new')return command('moveChartToSheet',{drawingId:id,name:(values.name ?? '').trim()});
        const point=sheetAddress(values.cell?.trim().toUpperCase()??'');
        if(!point)throw new Error(tools.label(['目标首格无效','Invalid destination']));
        const anchor={kind:'oneCell' as const,from:{...point,rowOffset:0,columnOffset:0},width:numeric(currentAnchor.width)||360,height:numeric(currentAnchor.height)||220};
        return values.destination===sheetId?command('setDrawingAnchor',{drawingId:id,anchor}):
          command('moveChartToSheet',{drawingId:id,targetSheetId:values.destination,anchor});
      },'position',(form,read)=>{
        const target=[...form.querySelectorAll<HTMLInputElement>('input')].at(-1);
        const apply=form.querySelector<HTMLButtonElement>('button[type=submit]');
        const initial=read().cell;
        const update=()=>{
          const v=read();
          if(target)target.disabled=v.destination==='new';
          if(apply)apply.disabled=v.destination===sheetId&&initial===v.cell;
        };
        form.addEventListener('input',update);form.addEventListener('change',update);update();
        return ()=>{form.removeEventListener('input',update);form.removeEventListener('change',update)};
      });
    const chartTools = [
      ...(drawing.chart ? [relocation()] : []),
      ...(plots.length && !chart.pivotSource ? [tools.command(['刷新图表数据','Refresh chart data'],'refresh-cw',
        sheetProtected ? undefined : command('refreshChartCaches',{drawingId:id}))] : []),
      ...(changeType ? [tools.form(['更改图表类型', 'Change Chart Type'], 'chart-column', [
        field('type', ['图表类型', 'Chart type'], plots.length===2?'combo':type, 'text', chartTypes.filter(([id]) => id!=='stock'
          &&(id!=='combo'||series.length===2)&&(id!=='pie'||series.length===1)&&
            (id!=='scatter'||series.every(s=>isList(s.rawCategories)&&s.rawCategories.length>0&&s.rawCategories.every(n=>n==null||typeof n==='number'))))),
      ], values => command('setChartType', { drawingId: id, chartType: values.type }))] : []),
      ...(axis && !chart.pivotSource ? [tools.form(['类别轴类型', 'Horizontal axis type'], 'move-horizontal', [
        field('type', ['轴类型', 'Axis type'], stringValue(axis.type), 'text', categoryAxes),
      ], values => command('setChartCategoryAxis', { drawingId: id, categoryAxis: values.type }))] : []),
      ...(trendSeries.length ? [tools.form(['线性趋势线', 'Linear trendline'], 'chart-no-axes-combined', [
        seriesField(trendSeries),
        field('equation', ['显示公式', 'Show equation'], records(trendSeries[0]?.trendlines).some(item => item.displayEquation === true) ? 'yes' : 'no', 'text', yesNo),
      ], values => command('setChartTrendline', { drawingId: id, seriesIndex: Number(values.series), displayEquation: values.equation === 'yes' }))] : []),
    ];
    const axisTools = valueAxes.length ? [
      ...(chartSeries.length ? [tools.form(['系列坐标轴', 'Series axis'], 'chart-combo', [seriesField(chartSeries), field('axis', ['坐标轴', 'Axis'], 'primary', 'text', valueAxis)],
        values => command('setChartSecondaryAxis', { drawingId: id, seriesIndex: Number(values.series), secondary: values.axis === 'secondary' }))] : []),
      ...valueAxes.map(axis => {
        const caption: Caption = axis.position === 'right' ? ['次数值轴范围', 'Secondary value-axis bounds']
          : axis.position === 'bottom' || axis.position === 'top' ? ['横向数值轴范围', 'Horizontal value-axis bounds'] : ['数值轴范围', 'Value-axis bounds'];
        return tools.form(caption, 'move-vertical', [
          field('minimum', ['最小值（空白为自动）', 'Minimum (blank for automatic)'], axis.minimum === undefined ? '' : String(axis.minimum), 'number'),
          field('maximum', ['最大值（空白为自动）', 'Maximum (blank for automatic)'], axis.maximum === undefined ? '' : String(axis.maximum), 'number'),
          field('logarithmicBase', ['对数底（2–1000，空白为线性）', 'Log base (2–1000, blank for linear)'], axis.logarithmicBase === undefined ? '' : String(axis.logarithmicBase), 'number'),
        ], values => command('setChartAxisScale', { drawingId: id, axisId: stringValue(axis.id),
          minimum: numberOrAuto(values.minimum), maximum: numberOrAuto(values.maximum), logarithmicBase: numberOrAuto(values.logarithmicBase) }));
      }),
    ] : [];
    const displayChart=(visibleOnly:boolean,blanks=stringValue(chart.displayBlanksAs)||'gap')=>
      command('setChartDisplay',{drawingId:id,visibleOnly,blanks});
    const category=sheetRange(stringValue(series[0]?.categoryFormula).replace(/^=/u,''));
    const byRows=Boolean(category&&category.start.row===category.end.row&&category.start.column!==category.end.column);
    // Row-based series keep the category labels above the data and the series names in its first column.
    const chartData=series.flatMap(item=>[byRows?item.nameFormula:item.categoryFormula??item.xFormula,item.valueFormula??item.yFormula])
      .flatMap(value=>sheetRange(stringValue(value).replace(/^=/u,''))??[]);
    const dataRef=chartData.length && chartData.every(area=>area.sheet===chartData[0]?.sheet)?
      "='"+(chartData[0]?.sheet??sheetName).replaceAll("'","''")+"'!"+
      abs(sheetColumn(Math.min(...chartData.map(area=>area.start.column)))+Math.min(...chartData.map(area=>area.start.row)))+':'+
      abs(sheetColumn(Math.max(...chartData.map(area=>area.end.column)))+Math.max(...chartData.map(area=>area.end.row))):'';
    const canReshape=changeType && !chart.pivotSource && !sheetProtected && series.every(item=>item.valueFormula && item.categoryFormula);
    const submitChart=(changes:ChartChange[])=>{
      const entries=changes.map(change=>({...change,sheetId,drawingId:id}));
      return tools.dispatch(entries.length===1?itemAt(entries, 0):{kind:'document.batch',commands:entries});
    };
    const openChart=(anchor:HTMLElement,mode:'data'|'layout'|'styles'|'format')=>
      sheetChartOptions(tools.app,anchor,mode,drawing,dataRef,byRows,canReshape,formulaTools.pickSheet,submitChart);
    const chartUI=series.length&&!chart.pivotSource&&sheetId?chartControls(tools,sheetId,drawing,formulaTools.drawingGrid,openChart,sheetProtected):undefined;
    const chartTabs:OfficeTab[]=[];
    if(chartUI&&(!drawing.partKind||['chart','title'].includes(String(drawing.partKind)))){
      chartTabs.push({...tools.tab('chartText',['文本工具','Text tools'],tools.group(['图表标题','Chart title'],
        ...objectFonts(tools,records(chart.titleParagraphs),{},sheetProtected||!records(chart.titleParagraphs).length,
          text=>tools.app.act(()=>tools.dispatch(command('setChartAppearance',{drawingId:id,element:'title',text})))),
        tools.form(['编辑标题','Edit title'],'type',[field('title',['标题','Title'],stringValue(chart.title))],
          sheetProtected?undefined:v=>command('setChartTitle',{drawingId:id,title:v.title})),
        tools.action(['设置标题格式','Format title'],'palette',a=>sheetChartOptions(tools.app,a,'format',{...drawing,partKind:'title'},dataRef,byRows,canReshape,formulaTools.pickSheet,submitChart),{disabled:sheetProtected||!chart.title}),
        tools.command(['删除标题','Delete title'],'trash-2',sheetProtected?undefined:command('setChartTitle',{drawingId:id,title:''})))),contextual:true});
    }
    if(chartUI){
      chartTabs.push({...tools.tab('chartDesign',['图表工具','Chart tools'],
        tools.group(['图表布局','Chart layouts'],chartUI.control,
          tools.action(['快速布局','Quick layout'],'layout-grid',a=>openChart(a,'layout'),{disabled:sheetProtected})),
        tools.group(['图表样式','Chart styles'],sheetChartStyleStrip(tools,chart,sheetProtected,submitChart),
          tools.action(['图表样式','Chart styles'],'chevron-down',a=>openChart(a,'styles'),{compact:true,disabled:sheetProtected})),
        tools.group(['图表类型','Chart type'],tools.action(['更改图表类型','Change chart type'],'chart-column',
          a=>changeChartGallery(tools,a,chart,chartTypes,v=>submitChart([{kind:'sheet.setChartType',...v}])),{disabled:sheetProtected||!changeType})),
        tools.group(['图表数据','Chart data'],
          tools.command(['切换行列','Switch row/column'],'repeat-2',canReshape&&dataRef?command('setChartSource',{drawingId:id,source:dataRef,rows:!byRows}):undefined),
          tools.action(['选择数据','Select data'],'table-properties',a=>openChart(a,'data'),{disabled:sheetProtected})),
        tools.group(['位置','Location'],relocation()),chartUI.current),contextual:true});
    }
    const displayTools=series.length&&!chart.pivotSource?[
      tools.command(['显示隐藏数据','Show hidden data'],'eye',displayChart(chart.plotVisibleOnly===false),{pressed:chart.plotVisibleOnly===false}),
      tools.menu(['空单元格','Empty cells'],'grid-2x2',[
        tools.item(['空距','Gaps'],displayChart(chart.plotVisibleOnly!==false,'gap')),
        tools.item(['零值','Zero'],displayChart(chart.plotVisibleOnly!==false,'zero')),
        ...(type==='line'||type==='scatter'?[tools.item(['用直线连接','Connect data points'],displayChart(chart.plotVisibleOnly!==false,'span'))]:[]),
      ],false,'position'),
      tools.action(['选择数据','Select data'],'table-properties',anchor=>openChart(anchor,'data')),
      tools.command(['切换行列','Switch row/column'],'repeat-2',canReshape&&dataRef?command('setChartSource',{
        drawingId:id,source:dataRef,rows:!byRows}):undefined),
      tools.action(['图表元素设置','Chart elements'],'plus',anchor=>openChart(anchor,'layout')),
      tools.action(['快速样式','Quick styles'],'paintbrush',anchor=>openChart(anchor,'styles')),
      tools.action(['设置元素格式','Format selection'],'palette',anchor=>openChart(anchor,'format')),
    ]:[];
    const markTools = chartSeries.length ? [
      tools.form(['图例', 'Legend'], 'list', [field('position', ['图例位置', 'Legend position'], legendOption, 'text', legendOptions)],
        values => command('setChartLegend', { drawingId: id, position: values.position })),
      tools.form(['数据标签', 'Data labels'], 'tag', [seriesField(chartSeries),
        field('position', ['标签位置', 'Label position'], stringValue(firstLabels.position) || 'outEnd', 'text', labelPositions),
        field('value', ['显示数值', 'Show value'], firstLabels.showValue === false ? 'no' : 'yes', 'text', yesNo),
        field('category', ['显示类别', 'Show category'], firstLabels.showCategory === true ? 'yes' : 'no', 'text', yesNo),
      ], values => command('setChartDataLabels', { drawingId: id, seriesIndex: Number(values.series), position: values.position,
        showValue: values.value === 'yes', showCategory: values.category === 'yes' })),
      tools.form(['误差线', 'Error bars'], 'chart-no-axes-combined', [seriesField(chartSeries),
        field('amount', ['正负固定误差', 'Fixed error amount'], String(priorError?.amount ?? 1), 'number'),
        field('endCaps', ['显示端帽', 'Show caps'], priorError?.endCaps !== false ? 'yes' : 'no', 'text', yesNo),
      ], values => command('setChartErrorBars', { drawingId: id, seriesIndex: Number(values.series), amount: Number(values.amount), endCaps: values.endCaps === 'yes' })),
    ] : [];
    const seriesTools = series.slice(0, 24).map((item, index) => {
      const name = stringValue(item.name);
      const categories = stringValue(item.categoryFormula ?? item.xFormula);
      const values = stringValue(item.valueFormula ?? item.yFormula);
      const canEditRange = !chart.pivotSource && categories && values;
      const fields = [field('name', ['系列名称', 'Series name'], name), ...(canEditRange ? [
        field('categories', ['类别区域', 'Category range'], categories), field('values', ['数值区域', 'Value range'], values),
      ] : [])];
      const caption: Caption = series.length > 1 ? ['编辑系列 ' + (index + 1), 'Edit series ' + (index + 1)] : ['编辑系列', 'Edit series'];
      return tools.form(caption, 'table', fields, next => command('updateChartSeries', { drawingId: id,
        seriesIndex: numeric(item.index),
        ...(next.name !== name ? { seriesName: next.name } : {}),
        ...(canEditRange && next.categories !== categories ? { categoriesFormula: next.categories } : {}),
        ...(canEditRange && next.values !== values ? { valuesFormula: next.values } : {}),
      }));
    });
    const picture = drawing.kind === 'image';
    const attachment = drawing.kind === 'attachment';
    const formControl = object(drawing.control);
    if (formControl.kind && controlTools) {
      const {type,settings}=controlTools;
      tabs.push({...tools.tab('drawing',['表单控件','Form control'],tools.group(['绑定','Binding'],settings,
        tools.form(['绑定返回值单元格','Link return-value cell'],'link',[
          field('target',['返回值单元格','Return-value cell'],stringValue(formControl.linkedCell)),
        ],sheetProtected||['label','group','button'].includes(type) ? undefined : values => command('setFormControlLink',{controlId:stringValue(formControl.id),linkedCell:values.target}))),
        tools.group(['移除','Remove'],tools.command(['删除控件','Delete control'],'trash-2',
          formControlDeletion(sheetId,formControl,sheetProtected&&sheetProtection.objects!==false)))),contextual:true});
      return tabs;
    }
    const graphicTools = [
      ...(picture&&stringValue(drawing.alt).startsWith('Mokrew Math: ')?[mathTool(tools,sheetId,cell,drawing,sheetProtected)]:[]),
      ...(attachment ? [tools.action(['下载附件','Download attachment'],'download',()=> {
        if(sheetId) tools.app.act(()=>view.sheetAttachment(sheetId,stringValue(id)));
      })] : []),
      ...(picture ? [
        tools.action(['图片压缩','Compress pictures'],'image-down',()=>itemAt(imageEdits, 4).run?.(),{disabled:sheetProtected}),
        pictureEditMenu(),
        tools.menu(['图片识别','Picture recognition'],'scan-text',pictureOcr),
      ] : []),
      tools.form(['替代文字', 'Alternative text'], 'type', [field('alt', ['描述', 'Description'], stringValue(drawing.alt))],
        sheetProtected ? undefined : values => command('setDrawingAlternativeText', { drawingId:id, alt:values.alt ?? '' })),
    ];
    const objectGroups=worksheetDrawingTools(tools,sheet,drawing,formulaTools.drawingGrid,sheetProtected,view.file,taskPanes.showSelection);
    const shape=drawing.kind==='shape';
    const inserts=shapeTools(tools,sheetId,formulaTools.drawingGrid,!sheetId||sheetProtected).shapes;
    tabs.push({ ...tools.tab('drawing', picture
      ? ['图片工具', 'Picture tools'] : attachment ? ['附件格式','Attachment format'] : ['绘图工具', 'Drawing tools'],
      ...(chartUI&&sheetId?[chartControls(tools,sheetId,drawing,formulaTools.drawingGrid,openChart,sheetProtected).current]:[]),
      ...(picture?[tools.group(['图片','Picture'],
        tools.action(['更改图片','Replace picture'],'image',control=>
          view.file(['选择替换图片','Choose replacement picture'],control,['png','jpeg','jpg','gif'],data=>
            tools.dispatch(command('replaceDrawingImage',{drawingId:id,mimeType:data.mime,dataBase64:data.base64}))),
        {disabled:sheetProtected}),pictures(true),
        splitTool(tools.action(['裁剪图片','Crop picture'],'crop',()=>cropPicture?.(),{disabled:sheetProtected||!cropPicture}),
          cropGallery(tools,sheet,drawing,sheetProtected,formulaTools.drawingGrid)))]:[]),
      ...(shape?[tools.group(['插入','Insert'],...inserts)]:[]),
      ...(objectGroups.styles?[objectGroups.styles]:[]),
      objectGroups.sizing,
      ...(picture?[pictureColors(tools,drawing,formulaTools.drawingGrid,palette.theme,sheetProtected,
        appearance=>tools.dispatch(command('setDrawingAppearance',{drawingId:id,appearance})))]:[]),
      objectGroups.positioning,
      tools.group(['绘图对象', 'Drawing object'], ...(shape?[]:inserts),...graphicTools),
      ...(chartTools.length ? [tools.group(['图表', 'Chart'], ...chartTools)] : []),
      ...(axisTools.length ? [tools.group(['坐标轴', 'Axes'], ...axisTools)] : []),
      ...(drawing.partName?[tools.group(['当前对象','Current selection'],tools.action([stringValue(drawing.partName),stringValue(drawing.partName)],
        'target',anchor=>openChart(anchor,'format')))]:[]),
      ...(markTools.length ? [tools.group(['图表元素', 'Chart elements'], ...markTools)] : []),
      ...(seriesTools.length ? [tools.group(['数据系列', 'Data series'], ...displayTools, ...seriesTools)] : []),
      tools.group(['位置与尺寸', 'Position and size'], tools.form(['位置与尺寸', 'Position and size'], 'move', [
        sheetNumberField(tools.app,'row',['起始行','Start row'],numeric(from.row)||1,
          {minimum:1,maximum:sheetLimits.rows,increment:1,integer:true}),
        sheetNumberField(tools.app,'column',['起始列','Start column'],numeric(from.column)||1,
          {minimum:1,maximum:sheetLimits.columns,increment:1,integer:true}),
        sheetNumberField(tools.app,'width',['宽度（px）','Width (px)'],numeric(currentAnchor.width)||310,
          {minimum:1/9525,increment:1,unit:['px','px']}),
        sheetNumberField(tools.app,'height',['高度（px）','Height (px)'],numeric(currentAnchor.height)||190,
          {minimum:1/9525,increment:1,unit:['px','px']}),
      ], sheetProtected ? undefined : values => command('setDrawingAnchor', { drawingId: id, anchor: { kind: 'oneCell',
        from: { row: Number(values.row), column: Number(values.column),
          rowOffset: numeric(from.rowOffset), columnOffset: numeric(from.columnOffset) },
        width: Number(values.width), height: Number(values.height) } })),
      tools.command(['删除对象', 'Delete object'], 'trash-2', drawing.slicer || drawing.timeline
        ? undefined : command('deleteDrawing', { drawingId: id })))), contextual: true });
    tabs.push(...chartTabs);
    if(objectGroups.textOptions)tabs.push({...tools.tab('drawingText',['文本工具','Text tools'],objectGroups.textOptions),contextual:true});
  }
  return tabs;
}
