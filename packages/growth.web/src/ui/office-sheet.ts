import { sheetChartOptions, openQuickChart } from './sheet-chart-options.js';
import { openSheetRangeSharing, openSheetSurveyIntake } from './sheet-distribution.js';
import { openSheetPageSetup, type RangePicker } from './sheet-page-setup.js';
import { gridPickButton,sheetSymbols,editAllowedRanges } from './sheet-tool-controls.js';
import { openSheetXmlMaps } from './sheet-xml-maps.js';
import type { createSheetClipboard } from './sheet-clipboard.js';
import { intersectsSheetMerge, sheetAddress, sheetAxes, sheetColumn, sheetColumnWidth, sheetRowPoints, sheetLimits, sheetRange } from '@mokrew/document/sheet-layout';
import type { SheetLayout } from '@mokrew/document/sheet-layout';
import { splitTool, numberActions, stepSize } from './sheet-style-actions.js';
import { icon, input, element, button, field as formField } from './dom.js';
import { numeric, object, records, solidColor, stringValue } from './office-ribbon.js';
import type { Caption, Fields, OfficeField, OfficeOption, OfficeTab } from './office-ribbon.js';
import { alignments, officeViewTools } from './office-workbench.js';
import type { OfficeView, SheetSelection, SheetSelectionEdit, SheetFillEdit } from './office-workbench.js';
import type { SheetDataTool } from './sheet-data-tools.js';
import { sheetAxisFit, sheetAxisSizes, sheetAxisVisibility } from './sheet-dimensions.js';
import type { SheetAxis } from './sheet-dimensions.js';
import type { SheetReviewRequest } from './sheet-review.js';
import { openSheetCsvImport } from './sheet-csv-import.js';
import { numericFilterCriteria } from './sheet-filter-tools.js';
import { openSheetSort } from './sheet-sorting.js';
import { openSheetNames } from './sheet-names.js';
import { attachmentThumbnail } from './word-embedded-object.js';
import { clearSheetSelection, editSheetHyperlink, sheetFontControls, sheetPasteControl, sheetSelectionStyle, sheetStyleButton, sheetStyleSelect } from './sheet-edit-controls.js';
import { sheetFormatPicker } from './sheet-format-pickers.js';
import type { SheetPalette } from './sheet-format-pickers.js';
import { sheetNumberField } from './sheet-number-field.js';

const numberFormats: readonly OfficeOption[] = [
  ['General', ['常规', 'General']], ['0', ['整数', 'Integer']], ['0.00', ['数值', 'Number']],
  ['#,##0.00', ['千位分隔', 'Thousands']], ['¥#,##0.00', ['货币', 'Currency']], ['0.00%', ['百分比', 'Percent']],
  ['yyyy-mm-dd', ['日期', 'Date']], ['hh:mm:ss', ['时间', 'Time']], ['0.00E+00', ['科学计数', 'Scientific']], ['@', ['文本', 'Text']],
];
const paperSizes: readonly OfficeOption[] = [['9', ['A4', 'A4']], ['8', ['A3', 'A3']], ['1', ['Letter', 'Letter']], ['5', ['Legal', 'Legal']]];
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
  ['radar', ['雷达图', 'Radar']],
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
const themePalettes: { name: Caption; accent: string[] }[] = [
  { name: ['Office', 'Office'], accent: ['4472C4','ED7D31','A5A5A5','FFC000','5B9BD5','70AD47'] },
  { name: ['海岸', 'Coast'], accent: ['1F728A','914C4C','4D7E6B','D39C44','637EAD','8C5B88'] },
  { name: ['暖土', 'Clay'], accent: ['A55337','5A7564','917352','C68144','597385','885E74'] },
];

export type SheetAuditAction = 'precedents' | 'dependents' | 'errors' | 'clear';

export function sheetRibbon(view: OfficeView, sheets: Fields[], selected: () => SheetSelection | undefined, drawing: Fields | undefined, calculation: Fields,
  namedStyles: Fields[], theme: Fields, workbookProtection: Fields, definedNames: () => Fields[], dateSystem: () => '1900' | '1904',
  audit: (action: SheetAuditAction, anchor: HTMLElement) => void, hasTrace: boolean,
  editNumberFormat: (anchor: HTMLElement, selection: SheetSelection) => void,
  editCellFormat: (anchor: HTMLElement, selection: SheetSelection, tab:string) => void,
  editDataValidation: (anchor: HTMLElement, selection: SheetSelection,quick?:boolean) => void,
  conditionalFormat: (anchor: HTMLElement, selection: SheetSelection) => void,
  dataTool: (mode: SheetDataTool, anchor: HTMLElement, selection: SheetSelection) => void,
  revisionHistory: ((anchor: HTMLElement) => void) | undefined,
  annotations: { open(anchor: HTMLElement, mode: SheetReviewRequest): void; available: boolean },
  transformSelection: (edit: SheetSelectionEdit) => Promise<void>,
  clipboard: ReturnType<typeof createSheetClipboard>, fillSelection: (edit: SheetFillEdit) => Promise<void>,
  painter: { mode?: 'once'|'persistent'; toggle(selection: SheetSelection,persistent?: boolean): void },
  cropPicture: (() => void) | undefined,palette:SheetPalette,formulaTools:{insert:()=>void;names:(anchor:HTMLElement)=>void;sum:(fn?:string)=>void;pick:RangePicker;symbol:(value:string)=>void;locate:(id:string,ref:string)=>void;
    pageHeadings:(fields:Fields)=>Promise<Fields>;pictureUrl:(resource:string)=>Promise<string>}): OfficeTab[] {
  const tools = view.tools;
  const reviewAction = (caption: Caption, icon: string, mode: SheetReviewRequest, disabled = false) =>
    tools.action(caption, icon, anchor => annotations.open(anchor, mode), { disabled });
  const target = selected();
  const sheetId = target?.sheet;
  const singleSortTarget = Boolean(sheetId) && (target?.ranges?.length ?? 1) === 1;
  const sheet = sheets.find(entry => entry.id === sheetId) ?? {};
  const style = target?.style ?? {};
  const mixedStyle = (field:string) => target?.mixedStyles?.includes(field) === true;
  const structureLocked = workbookProtection.lockStructure === true;
  const sheetProtection = object(sheet.protection);
  const sheetProtected = sheetProtection.sheet === true;
  const autoSum = () => tools.action(['自动求和','AutoSum'],'sigma',() => {
    const current = selected();
    if (!current || (current.ranges?.length ?? 1)>1) return;
    if (current.range===current.cell || current.range===current.cell+':'+current.cell) formulaTools.sum();
    else dispatch(command('autoSumSelection',{sheetId:current.sheet,range:current.range}));
  },{disabled:!singleSortTarget || sheetProtected});
  const aggregate=()=>tools.menu(['常用函数','Common functions'],'chevron-down',[
    ['SUM','求和'],['AVERAGE','平均值'],['COUNT','计数'],['MAX','最大值'],['MIN','最小值'],
  ].map(([fn,caption])=>({label:tools.label([caption!,fn!]),disabled:!singleSortTarget||sheetProtected,
    run:()=>formulaTools.sum(fn)})).concat([{label:tools.label(['其他函数…','More functions…']),disabled:!sheetId,run:formulaTools.insert}]),true,'position');
  const allowedRanges = records(sheet.protectedRanges).map(entry => ({ name: entry.name, ranges: entry.ranges,
    verifier: entry.verifier, securityDescriptors: entry.securityDescriptors }));
  const viewState = object(sheet.view);
  const range = target?.range ?? 'A1';
  const cell = target?.cell ?? 'A1';
  const rangePair = range.split(':');
  const first = sheetAddress(rangePair[0]!) ?? { row: 1, column: 1 };
  const last = sheetAddress(rangePair.at(-1)!) ?? first;
  const command = (kind: string, fields: Fields = {}) => ({ kind: 'sheet.' + kind, sheetId, ...fields });
  const rangeCommand = (kind: string, fields: Fields = {}) => command(kind, { range, ...fields });
  const styleCommand = (changes: Fields | null) => {
    const selection = selected();
    const protection = selection?.sheet===sheetId ? sheetProtection : object(sheets.find(item=>item.id===selection?.sheet)?.protection);
    return sheetSelectionStyle(selection,protection,changes);
  };
  const dispatch = (fields: Fields | undefined) => { if (fields) tools.app.act(() => tools.dispatch(fields)) };
  const field = (id: string, label: Caption, value = '', type = 'text', options?: readonly OfficeOption[]) => ({ id, label, value, type, options });
  const rangeField = field('range', ['区域', 'Range'], range);
  function sort(anchor: HTMLElement, multiple: boolean, direct=false): void {
    const selection = selected();
    if (!selection || (selection.ranges?.length ?? 1) !== 1) return;
    const position = anchor.getBoundingClientRect();
    tools.app.act(async () => {
      const proposal = await view.sheetData('selection-sort', {
        sheet: selection.sheet, ranges: [selection.range], cell: selection.cell,
      });
      const latest = selected();
      if (latest?.sheet !== selection.sheet || latest.range !== selection.range || latest.cell !== selection.cell) return;
      const saved = object(sheet.sortState ?? object(sheet.autoFilter).sortState);
      const open = (sortingRange: string) => {
        const bounds = sheetRange(sortingRange);
        const active = sheetAddress(selection.cell);
        const column = bounds && active && active.column >= bounds.start.column && active.column <= bounds.end.column ? active.column : undefined;
        if(direct && bounds && column && bounds.end.row>bounds.start.row) {
          dispatch(command('sortRange',{range:sortingRange,hasHeader:true,keys:[{column:column-bounds.start.column+1,order:'ascending'}]}));
          return;
        }
        if (multiple) {
          openSheetSort(tools.app, position, selection.sheet, sortingRange,
            saved.reference === sortingRange ? saved : {}, fields => tools.dispatch(fields), column, table && tableBounds && tableArea===sortingRange
              ? records(table.columns).map(c=>stringValue(c.name)) : sortingRange===proposal.headerRange ? records(proposal.headers).map(c=>stringValue(c.value)) : []);
          return;
        }
        const columnInRange = bounds && column !== undefined ? column - bounds.start.column + 1 : 1;
        const fields = [
          field('range', ['区域', 'Range'], sortingRange),
          field('column', ['区域内列号', 'Column in range'], String(columnInRange), 'number'),
          field('order', ['顺序', 'Order'], 'ascending', 'text', [['ascending', ['升序', 'Ascending']], ['descending', ['降序', 'Descending']]]),
          field('header', ['首行为标题', 'Header row'], bounds && bounds.end.row > bounds.start.row ? 'yes' : 'no', 'text', yesNo),
        ];
        tools.app.form(position, fields.map(spec => ({ ...spec, label: tools.label(spec.label),
          options: spec.options?.map(([value, caption]) => ({ value, label: tools.label(caption) })),
        })), values => tools.dispatch({ kind: 'sheet.sortRange', sheetId: selection.sheet, range: values.range,
          keys: [{ column: Number(values.column), order: values.order }], hasHeader: values.header === 'yes' }));
      };
      const expanded = stringValue(proposal.expanded);
      const sortingRange = stringValue(proposal.range) || selection.range;
      if (!expanded || direct) { open(expanded || sortingRange); return }
      tools.app.popups.menu(position, [
        { label: tools.label(['扩展到 ' + expanded, 'Expand to ' + expanded]), icon: 'table-2', run: () => open(expanded) },
        { label: tools.label(['仅排序 ' + sortingRange, 'Sort only ' + sortingRange]), icon: 'square-dashed', run: () => open(sortingRange) },
      ], { caption: tools.label(['排序范围', 'Sort scope']) });
    });
  }
  const sparklineTypes: readonly OfficeOption[] = [
    ['line',['折线','Line']], ['column',['柱形','Column']], ['stacked',['盈亏','Win/loss']],
  ];
  const sparklineFor = (selection: SheetSelection) => {
    const sheet = sheets.find(item => item.id === selection.sheet);
    return object(records(sheet?.sparklines).find(item => item.targetCell === selection.cell)?.group);
  };
  const currentSparkline = target && sparklineFor(target);
  const pivot = target && records(sheet.pivotReports).map(report => sheetRange(stringValue(report.reference))).find(bounds => {
    return bounds && target.row >= bounds.start.row && target.row <= bounds.end.row
      && target.column >= bounds.start.column && target.column <= bounds.end.column;
  });
  const inPivot = Boolean(pivot);
  const launchTool = (mode: SheetDataTool, caption: Caption, icon: string) => tools.action(caption, icon, anchor => {
    const selection = selected();
    if (selection) dataTool(mode, anchor, selection);
  }, { disabled: !sheetId || (mode === 'pivotDetails' || mode === 'pivotFields' || mode === 'pivotDock' || mode === 'pivotDesign' || mode === 'pivotFieldFilter' || mode === 'pivotSlicer')
    && !inPivot || mode==='formulaSteps'&&!target?.value.startsWith('=') || mode === 'spelling' && !window.mokrew?.checkSpelling });
  const filterRange = stringValue(object(sheet.autoFilter).reference) || range;
  const filterScope = field('range', ['区域', 'Range'], filterRange);
  const filterColumn = field('column', ['区域内列号', 'Column in range'],
    String(Math.max(1, first.column - (sheetAddress(filterRange.split(':')[0] ?? '')?.column ?? first.column) + 1)), 'number');
  const sheetName = stringValue(sheet.name);
  const escaped = "'" + sheetName.replace(/'/g, "''") + "'!";
  const abs = (address: string) => address.replace(/^([A-Z]+)([0-9]+)$/u, '$$$1$$$2');
  const pageDialog=()=>tools.action(['页面设置','Page Setup'],'file-cog',()=>{
    openSheetPageSetup(tools.app,sheet,sheets,range,formulaTools.pick,edit=>tools.dispatch(edit),formulaTools);
  },{disabled:!sheetId});
  const printCommand = (fields: Fields) => command('setPrintSettings', fields);
  const changeView = (fields: Fields) => sheetId ? command('setViewState', { workbookViewId: numeric(viewState.workbookViewId), ...fields }) : undefined;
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
      const [row, column] = anchor ?? [selection.row, selection.column];
      const activeView = object(sheets.find(entry => entry.id === selection.sheet)?.view);
      dispatch(command('setViewState', { sheetId: selection.sheet, workbookViewId: numeric(activeView.workbookViewId),
        pane: row > 1 || column > 1 ? {
          state: 'frozen', xSplit: column - 1, ySplit: row - 1, topLeftCell: sheetColumn(column) + row,
          activePane: row > 1 && column > 1 ? 'bottomRight' : row > 1 ? 'bottomLeft' : 'topRight',
        } : null }));
    },
  });
  const pane = object(viewState.pane);
  const split = tools.action(['拆分视图', 'Split view'], 'panels-top-left', () => {
    const selection = selected();
    if (!selection) return;
    const source = sheets.find(entry => entry.id === selection.sheet);
    const activeView = object(source?.view);
    const existing = object(activeView.pane);
    const axes = sheetAxes(object(source?.layout) as SheetLayout);
    const { row, column } = selection.row === 1 && selection.column === 1
      ? { row: 2, column: 2 } : selection;
    dispatch(command('setViewState', { sheetId: selection.sheet, workbookViewId: numeric(activeView.workbookViewId),
      pane: existing.state === 'split' ? null : { state: 'split', xSplit: Math.round(axes.columns.offset(column) * 15),
        ySplit: Math.round(axes.rows.offset(row) * 15), topLeftCell: sheetColumn(column) + row,
        activePane: row > 1 && column > 1 ? 'bottomRight' : row > 1 ? 'bottomLeft' : 'topRight' },
    }));
  }, { disabled: !target, pressed: pane.state === 'split' });
  const chartSource = escaped + range;
  const quickChart=(type:string,caption:Caption,glyph:string)=>tools.action(caption,glyph,anchorNode=>{
    if (!target) return;
    openQuickChart(tools.app,anchorNode,target,sheetName,type,chartTypes.map(([value,text])=>[value,tools.label(text)]),
      query=>view.sheetData('grid',query),settings=>tools.dispatch(command('addChart',settings)));
  },{disabled:!target||sheetProtected||last.column-first.column>23||last.row===first.row});
  const canRefreshCharts = !sheetProtected && records(sheet.drawings).some(item => {
    const chart = object(item.chart);
    return chart.format === 'classic' && !chart.pivotSource;
  });
  const anchor = { kind: 'oneCell', from: { row: first.row, column: first.column, rowOffset: 0, columnOffset: 0 }, width: 300, height: 180 };
  const pivotAnchor = !pivot ? anchor : { ...anchor, from: { ...anchor.from, row: pivot.start.row,
    column: Math.min(16_384, pivot.end.column + 2) } };
  const drawingForm = (caption: Caption, icon: string, kind: string, width: number, height: number, fields: OfficeField[]) =>
    tools.action(caption,icon,control => {
      const selection = selected();
      if (!selection) return;
      const placementFields = [field('at',['放置位置','Place at'],selection.cell),
        field('width',['宽度（像素）','Width (px)'],String(width),'number'),
        field('height',['高度（像素）','Height (px)'],String(height),'number')];
      tools.app.form(control.getBoundingClientRect(),[...fields,...placementFields].map(item => ({ ...item,label:tools.label(item.label),
        options:item.options?.map(([value,label])=>({value,label:tools.label(label)})),
      })),({at,width,height,...values}) => {
        const from=sheetAddress((at??'').trim().toUpperCase());
        if(!from||!(Number(width)>0&&Number(height)>0))throw new Error(tools.label(['请检查放置位置与尺寸。','Check location and size.']));
        return tools.dispatch(command(kind,{...values,sheetId:selection.sheet,
          anchor:{kind:'oneCell',from,width:Number(width),height:Number(height)}}));
      });
    },{disabled:!sheetId || sheetProtected});

  const [family,size,...decorations]=sheetFontControls(tools,style,styleCommand,palette,target?.mixedStyles);
  family.classList.add('office-font-family');
  size.classList.add('office-font-size');
  const horizontalAlignment = alignments.slice(0,3).map(([id,caption,icon])=>{
    const control = sheetStyleButton(tools,caption,icon,styleCommand,{alignment:{horizontal:id}},{compact:true,pressed:style.textAlign===id});
    if (mixedStyle('alignment')) control.setAttribute('aria-pressed','mixed');
    return control;
  });
  const wrapped = style.whiteSpace==='pre-wrap' && !mixedStyle('wrap');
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
  const styleOptions = namedStyles.filter(item => !item.hidden).map(item => {
    const name = stringValue(item.name);
    return {value:name,label:name,paint:{backgroundColor:'',backgroundImage:'',...object(item.preview)}};
  });
  const sheetCommand = (kind: string, fields: Fields = {}) => sheetId ? { kind: 'workbook.' + kind, sheetId, ...fields } : undefined;
  const hiddenSheets = sheets.filter(entry => entry.state === 'hidden');
  const canHideSheet = sheets.filter(entry => entry.state !== 'hidden' && entry.state !== 'veryHidden').length > 1;
  const boundary = { row: first.row, column: first.column };
  const notes=records(object(sheet.review).classicComments);
  const currentNote=notes.find(note=>note.ref===cell);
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
  const headerFooter = object(printSettings.headerFooter);
  const breakAt = (axis: 'row' | 'column', remove = false) => {
    const key = axis === 'row' ? 'rowBreaks' : 'columnBreaks';
    const id = axis === 'row' ? boundary.row - 1 : boundary.column - 1;
    const previous = records(object(printSettings[key]).breaks).map(item => ({ id: numeric(item.position),
      min: numeric(item.min), max: numeric(item.max), manual: item.manual === true, pivotCreated: item.pivotCreated === true }));
    if (remove && !previous.some(item => item.id === id && item.manual === true)) return undefined;
    const replacement = previous.filter(item => item.id !== id);
    if (!remove) replacement.push({ id, min: 0, max: axis === 'row' ? 16_383 : 1_048_575, manual: true, pivotCreated: false });
    return printCommand({ [key]: replacement });
  };
  const sourceTitles = stringValue(sheet.printTitles).split(/,(?=(?:[^']*'[^']*')*[^']*$)/u).map(term => term.slice(term.lastIndexOf('!') + 1));
  const printName = (name: 'Print_Titles' | 'Print_Area', formula?: string) => ({ kind: formula ? 'workbook.upsertDefinedName' : 'workbook.deleteDefinedName',
    scopeSheetId: sheetId, name: '_xlnm.' + name, ...(formula ? { formula } : {}) });
  const printScale = (fitToPage: boolean, setup: Fields) => ({ kind: 'document.batch', commands: [
    command('setProperties', { fitToPage }), printCommand({ pageSetup: setup }),
  ] });
  const printBands = [
    ['odd', ['常规页', 'Standard pages']], ['even', ['偶数页', 'Even pages']], ['first', ['首页', 'First page']],
  ] as const;
  const areaFormat = (key: 'Header' | 'Footer', caption: Caption) => tools.form(caption, key === 'Header' ? 'panel-top' : 'panel-bottom', printBands.map(([name, label]) =>
    field(name, label, stringValue(object(headerFooter[name + key]).raw))), sheetId ? values => {
    const updates = Object.fromEntries(printBands.map(([name]) => [name + key, values[name]?.trim() ?? '']));
    const keepOther = key === 'Header' ? 'Footer' : 'Header';
    return printCommand({ headerFooter: { ...updates,
      differentFirst: Boolean(updates['first' + key] || object(headerFooter['first' + keepOther]).raw),
      differentOddEven: Boolean(updates['even' + key] || object(headerFooter['even' + keepOther]).raw) } });
  } : undefined, 'position');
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
  const mergeControl = tools.action(['合并单元格', 'Merge cells'], 'merge', anchor => {
    const selection = selected();
    if (selection && canMerge(selection)) tools.app.act(() => view.sheetMerge(anchor,selection));
  }, { disabled: !canMerge(target) });
  mergeControl.setAttribute('aria-haspopup','menu');
  const mergeArea=sheetRange(range);
  const blockedTable=records(sheet.tables).find(entry=>{
    const b=sheetRange(stringValue(entry.range));
    return mergeArea && b && b.start.row<=mergeArea.end.row && b.end.row>=mergeArea.start.row &&
      b.start.column<=mergeArea.end.column && b.end.column>=mergeArea.start.column;
  });
  const mergeArrow=tools.action(['合并选项','Merge options'],'chevron-down',anchor=>{
    const selection=selected();
    if(!selection||!canMerge(selection))return;
    const position=anchor.getBoundingClientRect();
    const open=(variant:'all'|'center'|'rows')=>tools.app.act(()=>view.sheetMerge(anchor,selection,variant));
    tools.app.popups.menu(position,[
      {label:tools.label(['合并居中','Merge and center']),run:()=>open('center')},
      {label:tools.label(['跨列逐行合并','Merge across rows']),disabled:mergeArea?.start.column===mergeArea?.end.column,run:()=>open('rows')},
      {label:tools.label(['合并单元格','Merge cells']),run:()=>open('all')},
    ]);
  },{disabled:!canMerge(target),compact:true});
  if(blockedTable)for(const control of [mergeArrow,mergeControl]){
    control.setAttribute('disabled','');
    control.title=control.dataset.hint=tools.label(['不能合并表格内的单元格 · ','Cannot merge cells in a table · '])+stringValue(blockedTable.name);
  }
  const unmerge = () => {
    const selection = selected();
    if (!selection) return;
    const commands = selectionMerges(selection).map(merge => command('unmergeCells', {
      sheetId: selection.sheet,
      range: stringValue(merge.reference) || sheetColumn(numeric(merge.startColumn)) + numeric(merge.startRow)
        + ':' + sheetColumn(numeric(merge.endColumn)) + numeric(merge.endRow),
    }));
    dispatch(commands.length > 1 ? { kind: 'document.batch', commands } : commands[0]);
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
  const tableCommand = (action: string, properties: Fields = {}): Fields => command('manageStructuredTable',
    { action, ...(table ? { tableId: table.id } : {}), ...properties });
  const currentFilter=object(table?table.filter:sheet.autoFilter);
  const filterRef=stringValue(currentFilter.reference);
  const tableArea=tableBounds?sheetColumn(tableBounds.start.column)+tableBounds.start.row+':'+sheetColumn(tableBounds.end.column)+
    (tableBounds.end.row-(table?.totalsRowShown?1:0)):'';
  const filterTarget=tableArea||filterRef||range;
  const filterActions=(clear:boolean)=>records(currentFilter.columns).filter(col=>col.criteria).map(col=>command('setAutoFilterColumn',{
    ...(table?{tableId:table.id}:{}),reference:filterRef,columnId:col.columnId,criteria:clear?null:col.criteria}));
  const runFilters=(commands:Fields[])=>commands.length===1?commands[0]:commands.length?{kind:'document.batch',commands}:undefined;
  const toggleFilter=()=>{
    const allowed=sheetId && (!sheetProtected||sheetProtection.autoFilter===false);
    const toggle=table?command('updateTable',{tableId:table.id,autoFilter:!filterRef}):
      command('setAutoFilter',{filter:filterRef?null:{reference:filterTarget,columns:[]}});
    const toggleCommand=tools.action(['自动筛选','AutoFilter'],'filter',()=>{
      if(filterTarget.includes(':')) {dispatch(runFilters([...filterActions(true),toggle]));return}
      if(!target)return;
      tools.app.act(async()=>{
        const proposal=await view.sheetData('selection-sort',{sheet:target.sheet,ranges:[target.range],cell:target.cell});
        const current=selected();
        if(current?.sheet!==target.sheet||current.cell!==target.cell||current.range!==target.range)return;
        const reference=stringValue(proposal.expanded)||stringValue(proposal.range);
        if(!reference.includes(':'))throw new Error(tools.label(['请选择带有表头的区域。','Select a range containing a header row.']));
        await tools.dispatch(command('setAutoFilter',{filter:{reference,columns:[]}}));
      });
    },{disabled:!allowed||!singleSortTarget,pressed:Boolean(filterRef)});
    toggleCommand.dataset.hint=tools.label(table?['表格列筛选','Table column filter']:['工作表筛选','Worksheet filter'])+' · '+filterTarget;
    return toggleCommand;
  };
  const sortCurrent=(order:string)=>singleSortTarget&&filterTarget.includes(':')?command('sortRange',{
    range:filterTarget,hasHeader:true,keys:[{column:table?tableColumn+1:Math.max(1,(target?.column??1)-(sheetRange(filterTarget)?.start.column??1)+1),order}],
    ...(table && filterRef===tableArea?{tableId:table.id}:{}),
  }):undefined;
  const layout=object(sheet.layout) as SheetLayout;
  const axes=sheetAxes(layout);
  const currentSize=(axis:SheetAxis)=>Number((axis==='row'?sheetRowPoints(axes.rows.size(first.row)):
    sheetColumnWidth(axes.columns.size(first.column),layout.columnDigitWidth??7)).toFixed(2));
  const dimensions=(axis:SheetAxis,n:number)=>sheetAxisSizes(sheetId!,axis,[{min:first[axis],max:last[axis]}],n);
  const sizeAction=(axis:SheetAxis)=>{
    const column=axis==='column';
    const label=tools.label(column?['列宽','Column width']:['行高','Row height']);
    return {label,icon:column?'move-horizontal':'move-vertical',disabled:!target||sheetProtected,run:()=>{
      tools.app.form(view.pageTools,[{...sheetNumberField(tools.app,'size',column?['列宽','Column width']:['行高','Row height'],currentSize(axis),
        {minimum:0,maximum:column?255:409.5,increment:column?.25:1,unit:column?['字符','char']:['磅','pt']}),label,step:'any'}],
        v=>tools.dispatch(dimensions(axis,Number(v.size))));
    }};
  };
  const sortSplit=()=>splitTool(
        tools.action(['排序', 'Sort'],'arrow-down-up',anchor=>{
          if(tableArea||filterRef)dispatch(sortCurrent('ascending'));
          else sort(anchor,false,true);
        },{disabled:!singleSortTarget}),
        tools.action(['排序选项','Sort options'],'chevron-down',anchor=>sort(anchor,false),{disabled:!singleSortTarget,compact:true}));
  const directionFill=()=>{
    const directions=([
      ['down',['向下填充','Fill down']],['right',['向右填充','Fill right']],
      ['up',['向上填充','Fill up']],['left',['向左填充','Fill left']],
    ] as const).map(([direction,caption])=>{
      const vertical=direction==='down'||direction==='up';
      const edge=direction==='up'||direction==='left'?last:first;
      const source=vertical ? sheetColumn(first.column)+edge.row+':'+sheetColumn(last.column)+edge.row
        : sheetColumn(edge.column)+first.row+':'+sheetColumn(edge.column)+last.row;
      const visibleOnly=!!target?.visibleRange||!!filterRef;
      const fill=(visible:boolean)=>tools.app.act(()=>fillSelection({mode:'repeat',source,visibleOnly:visible}));
      const disabled=!target||(target.ranges?.length??1)>1||(vertical?first.row===last.row:first.column===last.column);
      return {label:tools.label(caption),shortcut:source,disabled,run:()=>fill(visibleOnly),
        ...(visibleOnly&&{children:[
          {label:tools.label(['仅填充可见单元格','Fill visible cells only']),run:()=>fill(true)},
          {label:tools.label(['包含隐藏单元格','Include hidden cells']),run:()=>fill(false)}]})};
    });
    return tools.menu(['填充','Fill'],'arrow-down-to-line',directions);
  };
  const selectedCount=(axis:SheetAxis)=>last[axis]-first[axis]+1;
  const tabs = [
    tools.tab('home', ['开始', 'Home'],
      tools.group(['剪贴板', 'Clipboard'], sheetPasteControl(tools,clipboard,target),
        tools.action(['复制选区', 'Copy range'], 'copy', () => tools.app.act(clipboard.copy), { disabled: !sheetId }),
        tools.action(['剪切选区', 'Cut range'], 'scissors', () => tools.app.act(clipboard.cut), { disabled: !sheetId }),
        tools.action(['复制活动格', 'Copy active cell'], 'copy', () => tools.app.act(() => navigator.clipboard.writeText(target?.value ?? '')), { disabled: !sheetId }),
        tools.action(['格式刷', 'Format painter'], 'paintbrush', () => { const active=selected(); if (active) painter.toggle(active,painter.mode==='persistent') },
          { pressed: Boolean(painter.mode), disabled: !target || sheetProtected && sheetProtection.formatCells !== false }),
        tools.action(['持续格式刷','Continuous format painter'],'repeat-2',()=>{ const active=selected(); if (active) painter.toggle(active,true) },
          { compact:true,pressed:painter.mode==='persistent',disabled:!target || sheetProtected && sheetProtection.formatCells!==false })),
      tools.group(['字体', 'Font'],tools.rows([family,size,stepSize(tools,style,styleCommand,true),stepSize(tools,style,styleCommand,false)],
        [...decorations,typography])),
      tools.group(['对齐', 'Alignment'], tools.rows([...horizontalAlignment,wrap], [
        splitTool(mergeControl,mergeArrow),
        tools.action(['取消合并', 'Unmerge cells'], 'split', unmerge, { disabled: !selectionMerges(target).length }),
        tools.menu(['垂直对齐', 'Vertical alignment'], 'move-vertical', vertical.map(([id, caption]) => tools.item(caption, styleCommand({ alignment: { vertical: id } }))), true, 'position'),
        tools.menu(['文字方向', 'Text orientation'], 'rotate-ccw', rotations.map(([value, caption]) => tools.item(caption, styleCommand({ alignment: { textRotation: Number(value) } }))), true, 'position'),
        tools.command(['增加缩进', 'Increase indent'], 'indent-increase', styleCommand({ alignment: { indent: Math.min(250, (numeric(style.indent) || 0) + 1) } }), { compact: true }),
        tools.command(['减少缩进', 'Decrease indent'], 'indent-decrease', styleCommand({ alignment: { indent: Math.max(0, (numeric(style.indent) || 0) - 1) } }), { compact: true }),
      ])),
      tools.group(['数字与样式', 'Numbers and styles'], tools.rows([
        sheetStyleSelect(tools,['数字格式','Number format'],stringValue(style.numberFormat)||'General',numberFormats,mixedStyle('numberFormat'),
          styleCommand({}) ? value=>dispatch(styleCommand({numberFormat:value})) : undefined),
      ], [
        ...numberActions(tools,target,styleCommand),
        tools.menu(['数据类型转换','Convert data types'],'repeat-2',[
          {label:tools.label(['转换为数值…','Convert to numbers…']),run:()=>tools.app.act(()=>transformSelection({operation:'to-number'}))},
          {label:tools.label(['转换为文本…','Convert to text…']),run:()=>tools.app.act(()=>transformSelection({operation:'to-text'}))},
        ],true,'position'),
        tools.action(['自定义格式', 'Custom number format'], 'hash', anchor => {
          const selection = selected();
          if (selection) editNumberFormat(anchor, selection);
        }, { compact:true, disabled: !styleCommand({}) }),

      ])),
      tools.group(['单元格', 'Cells'], tools.menu(['插入与删除', 'Insert and delete'], 'table-properties', [
        {label:tools.label(['已选 '+selectedCount('row')+' 行 × '+selectedCount('column')+' 列',
          selectedCount('row')+' rows × '+selectedCount('column')+' columns']),disabled:true,run:()=>{}},
        sizeAction('row'),sizeAction('column'),
        autoFit('row',['按内容调整行高','AutoFit Row Height'],'move-vertical'),
        autoFit('column',['按内容调整列宽','AutoFit Column Width'],'move-horizontal'),
        visibility(['隐藏所选行','Hide selected rows'],'row',true),
        visibility(['隐藏所选列','Hide selected columns'],'column',true),
        visibility(['取消隐藏所选行','Unhide selected rows'],'row',false),
        visibility(['取消隐藏所选列','Unhide selected columns'],'column',false),
        tools.item(['插入行', 'Insert rows'], sheetId ? command('insertRows', { beforeRow: first.row, count: last.row - first.row + 1 }) : undefined),
        tools.item(['插入列', 'Insert columns'], sheetId ? command('insertColumns', { beforeColumn: first.column, count: last.column - first.column + 1 }) : undefined),
        tools.item(['删除行', 'Delete rows'], sheetId ? command('deleteRows', { startRow: first.row, count: last.row - first.row + 1 }) : undefined),
        tools.item(['删除列', 'Delete columns'], sheetId ? command('deleteColumns', { startColumn: first.column, count: last.column - first.column + 1 }) : undefined),
        tools.item(['插入单元格，右移', 'Insert cells, shift right'], target && !sheetProtected && (target.ranges?.length ?? 1)===1
          ? command('insertCells', { range,direction:'right' }) : undefined),
        tools.item(['插入单元格，下移', 'Insert cells, shift down'], target && !sheetProtected && (target.ranges?.length ?? 1)===1
          ? command('insertCells', { range,direction:'down' }) : undefined),
        tools.item(['删除单元格，左移', 'Delete cells, shift left'], target && !sheetProtected && (target.ranges?.length ?? 1)===1
          ? command('deleteCells', { range,direction:'left' }) : undefined),
        tools.item(['删除单元格，上移', 'Delete cells, shift up'], target && !sheetProtected && (target.ranges?.length ?? 1)===1
          ? command('deleteCells', { range,direction:'up' }) : undefined),
      ]), tools.form(['行高', 'Row height'], 'move-vertical', [field('height', ['高度（pt）', 'Height (pt)'], String(currentSize('row')), 'number')],
        sheetId ? values => dimensions('row',Number(values.height)) : undefined),
      tools.form(['列宽', 'Column width'], 'move-horizontal', [field('width', ['字符数', 'Characters'], String(currentSize('column')), 'number')],
        sheetId ? values => dimensions('column',Number(values.width)) : undefined),
      tools.menu(['自动调整', 'AutoFit'], 'move', [
        autoFit('column', ['按内容调整列宽', 'AutoFit Column Width'], 'move-horizontal'),
        autoFit('row', ['按内容调整行高', 'AutoFit Row Height'], 'move-vertical'),
      ], false, 'position'),
      tools.menu(['行列可见性', 'Row and column visibility'], 'eye', [
        visibility(['隐藏所选行', 'Hide selected rows'], 'row', true), visibility(['隐藏所选列', 'Hide selected columns'], 'column', true),
        visibility(['取消隐藏所选行', 'Unhide selected rows'], 'row', false),
        visibility(['取消隐藏所选列', 'Unhide selected columns'], 'column', false),
      ], false, 'position')),
      tools.group(['样式','Styles'],tools.rows([
        sheetFormatPicker(tools,{caption:['单元格样式','Cell style'],value:stringValue(style.namedStyle),choices:styleOptions,
          mixed:mixedStyle('namedStyle'),gallery:true,preview:palette.preview,
          apply:styleCommand({}) && styleOptions.length ? value=>dispatch(styleCommand({namedStyle:value})) : undefined}),
      ], [
        tools.action(['条件格式', 'Conditional formatting'], 'palette', anchor => {
          const selection = selected();
          if (selection) conditionalFormat(anchor, selection);
        }, { disabled: !sheetId }),
        tools.form(['交替行色', 'Alternating row colors'], 'rows-3', [field('color', ['行填充颜色', 'Row fill color'], '#e6eff7', 'color')],
          sheetId && range.includes(':') ? ({ color }) => {
            const formula = `MOD(ROW()-${first.row},2)=0`;
            const existing = records(sheet.conditionalFormattingRules).find(rule => rule.type === 'expression'
              && Array.isArray(rule.ranges) && rule.ranges.length === 1 && rule.ranges[0] === range
              && Array.isArray(rule.formulas) && rule.formulas[0] === formula);
            return command('setConditionalFormattingRule', { type: 'expression', priority: existing?.priority ?? 1,
              ruleId: existing?.id, ranges: [range], formulas: [formula], format: { fill: color } });
          } : undefined, 'position'),
        tools.command(['清除格式', 'Clear formatting'], 'eraser', styleCommand(null), { compact: true }),
        lockCell(),
      ])),
      tools.group(['数据操作','Data operations'],
        directionFill(), splitTool(autoSum(), aggregate()), sortSplit(), toggleFilter(),
        tools.menu(['冻结窗格', 'Freeze panes'], 'panels-top-left', [
        paneOption(['冻结首行', 'Freeze top row'], [2, 1]), paneOption(['冻结首列', 'Freeze first column'], [1, 2]),
        paneOption(['冻结活动格上方和左侧', 'Freeze above and left of active cell']),
        paneOption(['取消冻结', 'Unfreeze panes'], [1, 1]),
      ], false, 'position'),
        tools.action(['查找', 'Find'], 'search', () => view.search()), tools.action(['替换', 'Replace'], 'replace', () => view.search(true))),
      tools.group(['工作表', 'Worksheets'], tools.form(['新建工作表', 'New sheet'], 'plus', [field('name', ['工作表名', 'Sheet name'], 'Sheet' + (sheets.length + 1))], structureLocked ? undefined : values => ({ kind: 'workbook.addSheet', name: values.name })),
        tools.form(['重命名工作表', 'Rename sheet'], 'pencil', [field('name', ['工作表名', 'Sheet name'], sheetName)], sheetId && !structureLocked ? values => sheetCommand('renameSheet', { name: values.name })! : undefined),
        tools.form(['复制工作表', 'Duplicate sheet'], 'copy-plus', [field('name', ['工作表名', 'Sheet name'], sheetName + ' (2)')], sheetId && !structureLocked ? values => sheetCommand('copySheet', { name: values.name })! : undefined),
        tools.command(['隐藏工作表', 'Hide sheet'], 'eye-off', canHideSheet && !structureLocked ? sheetCommand('setSheetState', { state: 'hidden' }) : undefined),
        tools.menu(['取消隐藏', 'Unhide'], 'eye', (structureLocked ? [] : hiddenSheets).map(entry => tools.item([stringValue(entry.name), stringValue(entry.name)], { kind: 'workbook.setSheetState', sheetId: entry.id, state: 'visible' })))),
      tools.group(['编辑', 'Editing'],
      tools.action(['填充序列','Fill series'],'list-ordered',anchor=>tools.app.form(anchor,[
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
      ], values=>fillSelection({mode:values.mode as SheetFillEdit['mode'],step:Number(values.step),unit:values.unit,
        visibleOnly:values.visibility==='visible'})),{disabled:!target || (target.ranges?.length ?? 1)>1 && !target.visibleRange}),
      tools.action(['转换与批量填写','Convert and fill selection'],'table-2',anchor => {
        const act = (operation: 'to-number' | 'to-text') => tools.app.act(() => transformSelection({operation}));
        tools.app.popups.menu(anchor,[
          { label: tools.label(['文本转换成数值','Convert text to numbers']), icon:'hash', run: () => act('to-number') },
          { label: tools.label(['数字和日期转换成文本','Convert numbers and dates to text']), icon:'type', run: () => act('to-text') },
          { label: tools.label(['批量插入文字','Insert text in selection']), icon:'text-cursor', run: () => tools.app.form(anchor,[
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
      tools.group(['表格', 'Tables'], tools.form(['表格', 'Table'], 'table-2', [
        rangeField, field('name', ['表名', 'Table name'], 'Table' + (tables.length + 1)),
        field('header', ['首行是表头', 'First row has headers'], 'yes', 'text', yesNo),
        field('columns', ['自定义列名（逗号分隔）', 'Custom column names (comma-separated)'])],
        sheetId && !sheetProtected ? values => {
          const names = values.columns?.trim() ? values.columns.split(',').map(name => name.trim()) : undefined;
          return tableCommand('create', { range: values.range ?? range, name: values.name, header: values.header !== 'no',
            ...(names ? { columns: names } : {}) });
        } : undefined), launchTool('pivot', ['数据透视表', 'PivotTable'], 'table-properties'),
        launchTool('pivotDetails', ['透视表详情', 'PivotTable details'], 'info'),
        launchTool('pivotFields', ['透视字段布局','Pivot fields and layout'], 'layout-list'),
        launchTool('pivotFieldFilter', ['透视字段筛选','Pivot field filter'], 'filter'),
        launchTool('pivotSlicer', ['插入透视表切片器','Insert PivotTable slicer'], 'list-filter')),
      tools.group(['图表', 'Charts'],
        quickChart('bar',['柱形图','Column chart'],'chart-column'),
        quickChart('line',['折线图','Line chart'],'chart-line'),
        quickChart('pie',['饼图','Pie chart'],'chart-pie'),
        tools.form(['插入图表', 'Insert chart'], 'chart-column', [
        field('type', ['图表类型', 'Chart type'], 'bar', 'text', chartTypes), field('title', ['标题', 'Title']),
        field('categories', ['类别区域', 'Category range'], chartSource), field('values', ['数值区域', 'Value range'], chartSource),
        field('seriesName', ['系列名称', 'Series name']), field('legend', ['显示图例', 'Show legend'], 'no', 'text', yesNo),
      ], sheetId ? values => command('addChart', { name: values.title || 'Chart', title: values.title, chartType: values.type,
        categoriesFormula: values.categories, valuesFormula: values.values, seriesName: values.seriesName, legend: values.legend === 'yes', anchor }) : undefined),
      tools.action(['生成图表看板','Create chart dashboard'],'layout-dashboard',control => {
        const selection = selected();
        if (!selection) return;
        tools.app.form(control.getBoundingClientRect(), [
          { id: 'name', label: tools.label(['看板工作表名称','Dashboard sheet name']), value: tools.label(['图表看板','Chart dashboard']) },
          { id: 'range', label: tools.label(['来源区域（首行为标题，首列为类别）','Source range (headers first, categories in first column)']), value: selection.range },
          { id: 'chartType', label: tools.label(['图表类型','Chart type']), options: chartTypes.filter(([type]) => type === 'bar' || type === 'line')
            .map(([value, caption]) => ({ value, label: tools.label(caption) })) },
        ], values => tools.dispatch({ kind: 'workbook.createChartDashboard', sheetId: selection.sheet, ...values }));
      }, { disabled: !target || structureLocked || (target.ranges?.length ?? 1) > 1 }),
      tools.command(['刷新当前工作表图表','Refresh worksheet charts'],'refresh-cw',canRefreshCharts ? command('refreshWorksheetCharts') : undefined),
      tools.form(['透视图', 'PivotChart'], 'chart-column', [
        field('type', ['图表类型', 'Chart type'], 'bar', 'text', chartTypes.filter(([id]) => id !== 'scatter')),
        field('title', ['标题', 'Title'], tools.label(['透视图', 'PivotChart'])),
      ], inPivot ? values => command('createPivotChart', { cell, name: values.title || 'PivotChart', title: values.title,
        chartType: values.type, anchor: pivotAnchor }) : undefined),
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
      tools.group(['迷你图', 'Sparklines'],tools.action(['插入迷你图','Insert sparkline'],'chart-no-axes-column',control => {
        const selection = selected();
        if (!selection) return;
        tools.app.form(control.getBoundingClientRect(),[
          { id:'source',label:tools.label(['数据区域','Data range']),value:selection.range === selection.cell ? '' : selection.range },
          { id:'destination',label:tools.label(['放置区域','Location range']),value:selection.cell },
          { id:'type',label:tools.label(['类型','Type']),options:sparklineTypes.map(([value,caption])=>({value,label:tools.label(caption)})) },
        ],values => tools.dispatch(command('insertSparkline',{sheetId:selection.sheet,...values})));
      },{disabled:!sheetId || sheetProtected})),
      tools.group(['表单控件','Form controls'],tools.action(['插入复选框','Insert checkbox'],'square-check',control => {
        const selection = selected();
        if (!selection) return;
        tools.app.form(control.getBoundingClientRect(),[
          {id:'name',label:tools.label(['标签','Label']),value:tools.label(['复选框','Check box'])},
        ],values => tools.dispatch(command('addFormCheckbox',{sheetId:selection.sheet,cell:selection.cell,name:values.name})));
      },{disabled:!sheetId || sheetProtected})),
      tools.group(['形状和文字','Shapes and text'],
        tools.action(['符号','Symbol'],'omega',anchor=>sheetSymbols(tools.app,anchor,stringValue(style.fontFamily),formulaTools.symbol),
          {disabled:!target || sheetProtected && style.locked!==false}),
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
      tools.group(['插图与链接', 'Illustrations and links'],
      tools.action(['相机','Camera'],'camera',control=>{
        const selection=selected();
        if(!selection) return;
        tools.app.form(control.getBoundingClientRect(),[
          {id:'source',label:tools.label(['引用范围','Source range']),value:selection.range===selection.cell ? '' : selection.range},
          {id:'name',label:tools.label(['名称','Name']),value:tools.label(['相机快照','Camera snapshot'])},
        ],({source,name})=>view.sheetCamera(selection,source ?? '',name ?? ''));
      },{disabled:!sheetId || sheetProtected}),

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
      tools.action(['插入附件','Insert attachment'],'paperclip',control=>{
        const selection=selected();
        if(!selection) return;
        view.file(['插入附件','Insert attachment'],control,[],data=>tools.dispatch(command('addFileAttachment',{
          sheetId:selection.sheet,cell:selection.cell,fileName:data.name,dataBase64:data.base64,previewBase64:attachmentThumbnail(data.name),
        })));
      },{disabled:!sheetId || sheetProtected}),
      tools.action(['链接','Link'],'link',control=>{
        const selection=selected();
        if (selection) editSheetHyperlink(tools,control.getBoundingClientRect(),selection.sheet,selection.cell);
      },{disabled:!sheetId || sheetProtected}))),
    tools.tab('layout', ['页面布局', 'Page layout'],
      tools.group(['背景','Background'],tools.action(['工作表背景图','Sheet background image'],'image',
        control=>view.file(['选择工作表背景图','Choose worksheet background image'],control,['png','jpg','jpeg','gif'],
          data=>tools.dispatch(command('setBackgroundImage',{image:{mimeType:data.mime,dataBase64:data.base64}}))),
        {disabled:!sheetId || sheetProtected}),
        tools.command(['移除工作表背景图','Remove sheet background image'],'image-off',
          sheetId && !sheetProtected && sheet.backgroundResourceId ? command('setBackgroundImage',{image:null}) : undefined)),
      tools.group(['主题', 'Themes'], tools.menu(['配色主题', 'Color themes'], 'palette', themePalettes.map(palette => tools.item(palette.name, {
        kind: 'workbook.setThemeColors', name: palette.name[1], colors: Object.fromEntries(palette.accent.map((rgb, index) => ['accent' + (index + 1), rgb])),
      }))), tools.form(['自定义主题颜色', 'Custom theme colors'], 'paint-bucket', [
        field('scheme', ['颜色方案名称', 'Color scheme name'], stringValue(theme.name) || 'Office'),
        ...themePalettes[0]!.accent.map((rgb, index) => {
          const color = 'accent' + (index + 1);
          return field(color, ['强调色 ' + (index + 1), 'Accent ' + (index + 1)], solidColor(object(theme.colors)[color]) || '#' + rgb, 'color');
        }),
      ], ({ scheme, ...colors }) => ({ kind: 'workbook.setThemeColors', name: scheme, colors }))),
      tools.group(['纸张', 'Paper'], pageDialog(),tools.menu(['纸张大小', 'Paper size'], 'files', paperSizes.map(([size, caption]) => tools.item(caption, sheetId ? printCommand({ pageSetup: { paperSize: Number(size) } }) : undefined))),
        tools.command(['纵向纸张', 'Portrait paper'], 'file', sheetId ? printCommand({ pageSetup: { orientation: 'portrait' } }) : undefined),
        tools.command(['横向纸张', 'Landscape paper'], 'rectangle-horizontal', sheetId ? printCommand({ pageSetup: { orientation: 'landscape' } }) : undefined),
        tools.form(['页边距', 'Margins'], 'move', [field('top', ['上（英寸）', 'Top (in)'], String(pageMargins.top ?? .75), 'number'), field('bottom', ['下（英寸）', 'Bottom (in)'], String(pageMargins.bottom ?? .75), 'number'),
          field('left', ['左（英寸）', 'Left (in)'], String(pageMargins.left ?? .7), 'number'), field('right', ['右（英寸）', 'Right (in)'], String(pageMargins.right ?? .7), 'number'),
          field('header', ['页眉（英寸）', 'Header (in)'], String(pageMargins.header ?? .3), 'number'), field('footer', ['页脚（英寸）', 'Footer (in)'], String(pageMargins.footer ?? .3), 'number'),
        ], sheetId ? values => printCommand({ pageMargins: Object.fromEntries(Object.entries(values).map(([key, value]) => [key, Number(value)])) }) : undefined)),
      tools.group(['打印区域', 'Print ranges'], tools.command(['设置打印区域', 'Set print area'], 'scan', sheetId ? printName('Print_Area', escaped + rangePair.map(abs).join(':')) : undefined),
        tools.command(['清除打印区域', 'Clear print area'], 'eraser', sheetId && sheet.printArea ? printName('Print_Area') : undefined, { compact: true }),
        tools.form(['重复打印标题', 'Repeat print titles'], 'rows-3', [field('rows', ['行范围', 'Row range'], sourceTitles.find(term => /^\$?\d/u.test(term))),
          field('columns', ['列范围', 'Column range'], sourceTitles.find(term => /^\$?[A-Z]/iu.test(term)))],
          sheetId ? values => printName('Print_Titles', [values.rows?.trim(), values.columns?.trim()].filter(Boolean).map(value => escaped + value).join(',')) : undefined)),
      tools.group(['分页符', 'Page breaks'],
        tools.command(['插入行分页符', 'Insert row page break'], 'separator-horizontal', sheetId && first.row > 1 ? breakAt('row') : undefined),
        tools.command(['插入列分页符', 'Insert column page break'], 'separator-vertical', sheetId && first.column > 1 ? breakAt('column') : undefined),
        tools.menu(['移除当前分页符', 'Remove current page break'], 'eraser', [
          tools.item(['移除行分页符', 'Remove row page break'], sheetId ? breakAt('row', true) : undefined),
          tools.item(['移除列分页符', 'Remove column page break'], sheetId ? breakAt('column', true) : undefined),
        ], true, 'position'),
        tools.command(['重置分页符', 'Reset page breaks'], 'rotate-ccw', sheetId ? printCommand({ rowBreaks: null, columnBreaks: null }) : undefined),
      ),
      tools.group(['打印版式', 'Print layout'],
        tools.form(['打印缩放', 'Print scale'], 'scaling', [field('scale', ['百分比', 'Percentage'], String(pageSetup.scale ?? 100), 'number')], sheetId ? values => printScale(false, { scale: Number(values.scale) }) : undefined),
        tools.form(['适应页数', 'Fit to pages'], 'maximize', [field('width', ['横向页数', 'Pages wide'], String(pageSetup.fitToWidth ?? 1), 'number'),
          field('height', ['纵向页数', 'Pages tall'], String(pageSetup.fitToHeight ?? 1), 'number')], sheetId ? values => printScale(true, { fitToWidth: Number(values.width), fitToHeight: Number(values.height) }) : undefined),
        tools.menu(['打印顺序', 'Page order'], 'move', [
          tools.item(['先纵向后横向', 'Down then over'], sheetId ? printCommand({ pageSetup: { pageOrder: 'downThenOver' } }) : undefined),
          tools.item(['先横向后纵向', 'Over then down'], sheetId ? printCommand({ pageSetup: { pageOrder: 'overThenDown' } }) : undefined),
        ], true, 'position'),
        tools.command(['打印网格线', 'Print gridlines'], 'grid-2x2', sheetId ? printCommand({ printOptions: { gridLines: !printOptions.gridLines } }) : undefined, { pressed: printOptions.gridLines === true, compact: true }),
        tools.command(['打印行列标题', 'Print row and column headings'], 'table-properties', sheetId ? printCommand({ printOptions: { headings: !printOptions.headings } }) : undefined, { pressed: printOptions.headings === true, compact: true })),
      tools.group(['页眉与页脚', 'Header and footer'], areaFormat('Header', ['编辑页眉', 'Edit header']), areaFormat('Footer', ['编辑页脚', 'Edit footer']))),
    tools.tab('formulas', ['公式', 'Formulas'],
      tools.group(['函数', 'Functions'], tools.action(['插入函数', 'Insert function'], 'function-square',formulaTools.insert,
        {disabled:!sheetId}),autoSum(),aggregate()),
      tools.group(['名称与计算', 'Names and calculation'],
      tools.action(['使用名称','Use a name'],'tag',formulaTools.names,
        {disabled:!sheetId||(!definedNames().length&&!sheets.some(row=>records(row.tables).length))}),
      tools.action(['名称管理器','Name manager'],'tags',anchor => {
        openSheetNames(tools.app,anchor,sheets,escaped+rangePair.map(abs).join(':'),definedNames,fields=>tools.dispatch(fields));
      }),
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
        ['auto', ['自动', 'Automatic']], ['autoNoTable', ['自动（数据表除外）', 'Automatic except data tables']],
        ['manual', ['手动', 'Manual']],
      ], mode => dispatch({ kind: 'workbook.setCalculation', mode })),
      tools.select(['引用样式','Reference style'],stringValue(calculation.referenceMode) || 'A1',[
        ['A1',['A1','A1']], ['R1C1',['R1C1','R1C1']],
      ], referenceMode=>dispatch({kind:'workbook.setCalculation',referenceMode})),
      tools.command(['重新计算', 'Recalculate workbook'], 'calculator', { kind: 'workbook.recalculate' }),
      tools.command(['重算当前工作表', 'Calculate current sheet'], 'refresh-cw', sheetId ? { kind: 'sheet.recalculate', sheetId } : undefined),
      tools.action(['实时数据连接','Real-time data connection'],'activity', anchor => view.sheetRtd(anchor)),
      tools.command(['显示公式', 'Show formulas'], 'function-square', changeView({ showFormulas: !viewState.showFormulas }), { pressed: Boolean(viewState.showFormulas) })),
      tools.group(['公式审核', 'Formula auditing'],
        launchTool('formulaSteps',['公式求值','Evaluate formula'],'list-ordered'),
        launchTool('formulaGroup',['编辑公式组','Edit formula group'],'function-square'),
        tools.action(['追踪引用单元格', 'Trace precedents'], 'arrow-left-to-line', anchor => audit('precedents', anchor), { disabled: !sheetId }),
        tools.action(['追踪从属单元格', 'Trace dependents'], 'arrow-right-to-line', anchor => audit('dependents', anchor), { disabled: !sheetId }),
        tools.action(['错误检查', 'Error checking'], 'circle-alert', anchor => audit('errors', anchor), { disabled: !sheetId }),
        tools.action(['转换公式为固定数值','Freeze numeric formulas'],'hash',anchor=>{
          const selection=selected();
          if (selection) dataTool('freezeFormula',anchor,selection);
        },{disabled:!target}),
        tools.action(['清除公式追踪', 'Clear tracing'], 'eraser', anchor => audit('clear', anchor), { disabled: !hasTrace }))),
    tools.tab('data', ['数据', 'Data'],
      tools.group(['排序与筛选', 'Sort and filter'],
      toggleFilter(),
      tools.command(['全部显示','Show all records'],'filter-x',runFilters(filterActions(true))),
      tools.command(['重新应用','Reapply filter'],'refresh-cw',runFilters(filterActions(false))),
      tools.command(['升序','Ascending'],'arrow-up',sortCurrent('ascending'),{compact:true}),
      tools.command(['降序','Descending'],'arrow-down',sortCurrent('descending'),{compact:true}),
      sortSplit(),
      tools.action(['多列排序','Multilevel sort'],'list-ordered', anchor => sort(anchor, true), { disabled: !singleSortTarget }),
      tools.form(['按颜色排序','Sort by color'],'palette',[filterScope,filterColumn,
        field('color',['颜色','Color'],'#ffff00','color'),
        field('source',['颜色类型','Color type'],'cellColor','text',[['cellColor',['填充色','Cell fill']],['fontColor',['字体色','Font color']]]),
        field('order',['位置','Position'],'ascending','text',[['ascending',['置顶','On top']],['descending',['置底','On bottom']]])],
        singleSortTarget?values=>command('sortRange',{range:values.range,hasHeader:true,
          ...(table && values.range===filterRef?{tableId:table.id}:{}),
          keys:[{column:Number(values.column),order:values.order,sortBy:values.source,color:values.color}]}):undefined),
      tools.form(['按颜色筛选','Filter by color'],'paint-bucket',[filterScope,filterColumn,
        field('color',['颜色','Color'],'#FFFF00','color'),
        field('source',['颜色类型','Color type'],'fill','text', [['fill',['填充色','Cell fill']],['font',['字体色','Font color']]])],
        sheetId ? values => command('setAutoFilterColumn',{ reference:values.range,columnId:Number(values.column)-1,
          color:values.color,criteria:{kind:'color',cellColor:values.source==='fill'} }) : undefined),
      tools.form(['筛选', 'Filter'], 'filter', [filterScope, filterColumn, field('values', ['保留值（逗号分隔）', 'Keep values (comma-separated)'])],
        sheetId ? values => rangeCommand('filterRange', { range: values.range, column: Number(values.column), acceptedValues: values.values?.split(',').map(value => value.trim()), hasHeader: true }) : undefined),
      tools.form(['按数值区间筛选', 'Filter numeric range'], 'sliders-horizontal', [filterScope, filterColumn,
        field('minimum', ['最小值（含）', 'Minimum, inclusive'], '', 'number'),
        field('maximum', ['最大值（含）', 'Maximum, inclusive'], '', 'number')],
      sheetId ? values => command('setAutoFilterColumn', { reference: values.range, columnId: Number(values.column) - 1,
        criteria: numericFilterCriteria(values.minimum, values.maximum) }) : undefined)),
      tools.group(['数据工具', 'Data tools'], launchTool('split', ['分列', 'Text to columns'], 'columns-2'),
        launchTool('smartFill',['智能填充','Smart fill'],'sparkles'),
      tools.action(['下拉列表','Drop-down list'],'list',anchor=>{
        const selection=selected();
        if(selection)editDataValidation(anchor,selection,true);
      },{disabled:!sheetId || sheetProtected}),
      tools.menu(['重复项','Duplicates'],'copy',[
        {label:tools.label(['检查重复值','Inspect duplicates']),run:()=>{if(target)dataTool('inspect',view.pageTools,target)}},
        {label:tools.label(['标记重复值','Highlight duplicates']),run:()=>dispatch(command('setConditionalFormattingRule',{
          ranges:[range],priority:1,type:'duplicateValues',formulas:[],stopIfTrue:false,format:{fill:'#ffc7ce',color:'#9c0006'}}))},
        {label:tools.label(['删除重复项…','Remove duplicates…']),run:()=>{if(target)dataTool('remove',view.pageTools,target)}},
      ]),
      tools.action(['数据验证', 'Data validation'], 'list-checks', anchor => {
        const selection = selected();
        if (selection) editDataValidation(anchor, selection);
      }, { disabled: !sheetId })),
      tools.group(['整理记录','Organize records'],
      launchTool('remove', ['删除重复项', 'Remove duplicates'], 'list-filter'),
      launchTool('inspect', ['检查重复值', 'Inspect duplicate values'], 'scan-search'),
      launchTool('records', ['录入记录单', 'Data form'], 'clipboard'),
      launchTool('subtotal', ['分类汇总', 'Subtotals'], 'list-tree'),
      launchTool('consolidate', ['合并计算', 'Consolidate'], 'table-2'),
      launchTool('compareRanges',['数据对比','Compare data'],'columns-2'),
      launchTool('appendSheets',['按行追加工作表','Append worksheet rows'],'rows-3'),
      launchTool('cleanup', ['清理预览', 'Cleanup preview'], 'eraser')),
      tools.group(['表单', 'Forms'],tools.action(['查看表单来料','View form responses'],'clipboard-list',anchor=>{
        const selection=selected();
        if (selection) openSheetSurveyIntake(view,anchor,selection);
      },{disabled:!target})),
      tools.group(['工作表整理','Worksheets'],tools.action(['分拆工作表','Split worksheet'],'table-properties',anchor=>{
        const selection=selected();
        if (selection) dataTool('splitWorksheet',anchor,selection);
      },{disabled:!target || structureLocked || (target.ranges?.length ?? 1)>1})),
      tools.group(['分组','Outline'],tools.menu(['行列分组','Group rows or columns'],'list-tree',[
        ...(['row','column'] as const).flatMap(axis=>{
          const from = first[axis], to = last[axis];
          const group=records(sheet.outlineGroups).filter(item=>item.axis===axis &&
            (numeric(item.first)<=from && numeric(item.last)>=to || numeric(item.summary)===from && from===to))
            .sort((a,b)=>numeric(b.level)-numeric(a.level))[0];
          const toggle=(collapsed:boolean)=>sheetId && !sheetProtected && group && Boolean(group.collapsed)!==collapsed
            ? command('setOutline',{axis,action:collapsed?'collapse':'expand',first:group.first,last:group.last,level:group.level}):undefined;
          const outline = (action: string) => sheetId && !object(sheet.protection).sheet && (target?.ranges?.length ?? 1)===1 && to-from<1_000
            ? command('setOutline',{axis,action,first:from,last:to}) : undefined;
          return axis==='row' ? [
            tools.item(['分组所选行','Group selected rows'],outline('group')),
            tools.item(['展开行明细','Expand row details'],toggle(false)),
            tools.item(['折叠行明细','Collapse row details'],toggle(true)),
            tools.item(['取消所选行分组','Ungroup selected rows'],outline('ungroup')),
          ] : [
            tools.item(['分组所选列','Group selected columns'],outline('group')),
            tools.item(['展开列明细','Expand column details'],toggle(false)),
            tools.item(['折叠列明细','Collapse column details'],toggle(true)),
            tools.item(['取消所选列分组','Ungroup selected columns'],outline('ungroup')),
          ];
        }),
      ])),
      tools.group(['导入', 'Import'], tools.action(['导入文本或 CSV','Import text or CSV'],'file-input',anchor => {
        const selection = selected();
        if (selection) openSheetCsvImport(view,anchor,selection,sheets.map(item => stringValue(item.name)),structureLocked,dateSystem);
      },{ disabled:!target })),
      tools.group(['模拟分析','What-if analysis'],launchTool('whatIfScenario',['方案管理器','Scenario manager'],'list-checks'),
        launchTool('whatIfTable',['模拟数据表','Data table'],'table-2'),
        launchTool('whatIfSeek',['单变量求解','Goal Seek'],'target'),launchTool('solver',['规划求解','Solver'],'sliders-horizontal')),
      tools.group(['XML', 'XML'],tools.action(['XML 映射','XML mappings'],'file-code',anchor => openSheetXmlMaps(view,anchor)))),
    tools.tab('review', ['审阅', 'Review'],
      tools.group(['校对','Proofing'],launchTool('spelling',['拼写检查','Spelling'],'spell-check')),
      tools.group(['共享','Share'],tools.action(['分享单元格范围','Share cell range'],'share-2',anchor=>{
        const selection=selected();
        if (selection) openSheetRangeSharing(view,anchor,selection,sheets);
      },{disabled:!target})),
      tools.group(['修订', 'Revisions'], tools.action(['工作簿修订历史', 'Workbook revision history'], 'history',
        anchor => revisionHistory?.(anchor), { disabled: !revisionHistory })),
      tools.group(['批注与备注', 'Comments and notes'],
        tools.command(['显示或隐藏备注','Show or hide note'],'message-square',
          currentNote&&!sheetProtected?command('setCommentLayout',{cell,visible:!currentNote.visible}):undefined,{pressed:!!currentNote?.visible}),
        tools.menu(['重置备注位置','Reset note position'],'move',[
          tools.item(['仅重置当前备注位置和大小','Reset this note position and size'],currentNote&&!sheetProtected?
            command('setCommentLayout',{cell,reset:true}):undefined),
          tools.item(['重置本表 '+notes.length+' 条备注位置和大小','Reset position and size of all '+notes.length+' notes'],
            !sheetProtected&&notes.length?{kind:'document.batch',commands:notes.map(note=>command('setCommentLayout',{cell:note.ref,reset:true}))}:undefined),
        ]),
        reviewAction(['批注与备注', 'Comments and notes'], 'messages-square', 'view', !sheetId),
        reviewAction(['新建批注', 'New comment'], 'message-square-plus', 'newThread', !sheetId),
        reviewAction(['新建备注', 'New note'], 'sticky-note', 'newNote', !sheetId),
        reviewAction(['上一条批注或备注', 'Previous comment or note'], 'chevron-left', 'previous', !annotations.available),
        reviewAction(['下一条批注或备注', 'Next comment or note'], 'chevron-right', 'next', !annotations.available),
        tools.command(['删除备注', 'Delete note'], 'trash-2', sheetId
          && records(object(sheet.review).classicComments).some(note => note.ref === cell)
          ? command('deleteComment', { cell }) : undefined)),
      tools.group(['保护', 'Protection'],
        lockCell(),
        tools.action(['管理允许编辑区域','Manage editable ranges'],'list-checks',anchor=>{
          if(sheetId)editAllowedRanges(tools.app,anchor,allowedRanges,range,sheetProtected,
            ref=>formulaTools.locate(sheetId,ref),ranges=>tools.dispatch(command('setProtectedRanges',{ranges})));
        },{disabled:!sheetId}),
        tools.command(['保护工作簿结构', 'Protect workbook structure'], 'shield', !structureLocked
          ? { kind: 'workbook.setSecurity', lockStructure: true } : undefined),
        tools.command(['取消工作簿结构保护', 'Unprotect workbook structure'], 'shield-off', structureLocked && !workbookProtection.workbookVerifier
          ? { kind: 'workbook.setSecurity', lockStructure: false } : undefined),
        tools.command(['保护工作表', 'Protect sheet'], 'lock', sheetId && !sheetProtected
          ? command('setProtection', { protection: { sheet: true, objects: true, scenarios: true } }) : undefined),
        tools.command(['取消工作表保护', 'Unprotect sheet'], 'lock-open', sheetId && sheetProtected && !sheetProtection.verifier
          ? command('setProtection', { protection: null }) : undefined),
        tools.form(['允许编辑区域', 'Allow edit ranges'], 'square-dashed', [field('name', ['名称', 'Name']),
          field('ranges', ['单元格范围', 'Cell ranges'], range)], sheetId && !sheetProtected ? values => {
            const name = values.name?.trim();
            const ranges = values.ranges?.trim().split(/\s+/u).filter(Boolean);
            if (!name || !ranges?.length) throw new Error(tools.label(['请输入名称和单元格范围', 'Enter a name and cell ranges']));
            const previous = allowedRanges.find(entry => stringValue(entry.name).toLowerCase() === name.toLowerCase());
            return command('setProtectedRanges', { ranges: [...allowedRanges.filter(entry => entry !== previous), { ...previous, name, ranges }] });
          } : undefined))),
    tools.tab('view', ['视图', 'View'], tools.group(['工作表视图', 'Worksheet view'], view.pageTools,pageDialog()),
      tools.group(['显示', 'Show'], tools.command(['网格线', 'Gridlines'], 'grid-2x2', changeView({ showGridLines: viewState.showGridLines === false }), { pressed: viewState.showGridLines !== false }),
        tools.command(['行列标题', 'Row and column headings'], 'table-2', changeView({ showRowColumnHeaders: viewState.showRowColumnHeaders === false }), { pressed: viewState.showRowColumnHeaders !== false }),
        ...officeViewTools(view, ['properties'])),
      tools.group(['窗格', 'Panes'], tools.menu(['冻结窗格', 'Freeze panes'], 'panels-top-left', [
        paneOption(['冻结首行', 'Freeze top row'], [2, 1]), paneOption(['冻结首列', 'Freeze first column'], [1, 2]),
        paneOption(['冻结活动格上方和左侧', 'Freeze above and left of active cell']),
        paneOption(['取消冻结', 'Unfreeze panes'], [1, 1]),
      ], false, 'position'), split)),
  ];
  const home=tabs[0]!;
  const brush=home.groups[0]!.controls.find(node=>node.getAttribute('aria-label')===tools.label(['格式刷','Format painter']));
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
    home.groups[index]!.launcher=tools.action(caption,'arrow-down-right',anchor=>{
      const selection=selected();
      if (selection) editCellFormat(anchor,selection,tab);
    },{disabled:!styleCommand({}),compact:true});
  }
  if (inPivot) {
    tabs.push({...tools.tab('pivot',['透视表分析','Pivot analysis'],tools.group(['字段','Fields'],
      launchTool('pivotDock',['字段列表','Field list'],'list'),
      launchTool('pivotFields',['字段设置','Field settings'],'settings'),
      launchTool('pivotFieldFilter',['透视字段筛选','Pivot field filter'],'filter'),
      launchTool('pivotDetails',['显示明细','Show details'],'list-tree'),
      launchTool('pivotSlicer',['插入切片器','Insert slicer'],'sliders-horizontal'))),contextual:true});
  }
  if (inPivot) tabs.push({...tools.tab('pivotDesign',['透视表设计','Pivot design'],
    tools.group(['布局与样式','Layout and styles'],launchTool('pivotDesign',['报表布局与样式','Report layout and styles'],'table-properties'),
      launchTool('pivotDock',['值字段设置','Value field settings'],'sigma'))),contextual:true});
  if (table && !sheetProtected) {
    const headerShown = numeric(table.headerRowCount) > 0;
    const tableName=input(tools.label(['当前表名','Current table name']),stringValue(table.name));
    tableName.classList.add('office-select');
    tableName.onfocus=()=>tableName.select();
    tableName.oninput=()=>tableName.setCustomValidity('');
    tableName.onkeydown=event=>{
      if (event.isComposing) return;
      if (event.key==='Escape') { tableName.value=stringValue(table.name);tableName.setCustomValidity('');tableName.blur() }
      if (event.key!=='Enter') return;
      event.preventDefault();
      const name=tableName.value.trim();
      if (!name||sheetAddress(name)||/[\s\[\]]/u.test(name)||sheets.flatMap(item=>records(item.tables)).some(item=>
        item.id!==table.id&&stringValue(item.name).toLowerCase()===name.toLowerCase())) {
        tableName.setCustomValidity(tools.label(['请输入有效且唯一的表名','Choose a valid and unique table name']));
        tableName.reportValidity();
      } else if (name!==table.name) dispatch(command('updateTable',{tableId:table.id,name}));
    };
    const tableStyle=object(table.style);
    const patchTable=(patch:Fields)=>command('updateTable',{tableId:table.id,style:{...tableStyle,...patch}});
    const option=(key:string,label:Caption)=>tools.command(label,'table-2',patchTable({[key]:!tableStyle[key]}),{pressed:tableStyle[key]===true});
    const gallery=tools.action(['表格样式','Table styles'],'palette',anchor=>{
      const panel=element('div','menu sheet-table-gallery');
      const preview=element('table','sheet-table-style-preview');
      const caption=element('caption');
      const body=element('tbody');
      preview.append(caption,body);
      let turn=0;
      const show=async(name:string)=>{
        const ticket=++turn;
        const response=await view.sheetData('table-style-preview',{sheet:sheetId,tableId:table.id,style:name});
        if(!panel.isConnected||turn!==ticket||selected()?.sheet!==sheetId)return;
        caption.textContent=stringValue(table.displayName)+' · '+name;
        body.replaceChildren(...records(response.rows).map(row=>{
          const line=element('tr');
          for (const cell of records(row.cells)){
            const td=element('td','',stringValue(cell.value));
            const paint=object(cell.style);
            for (const prop of ['backgroundColor','color','fontWeight','fontStyle','borderBottom','borderTop'] as const)
              if (paint[prop]) td.style[prop]=String(paint[prop]);
            line.append(td);
          }
          return line;
        }));
      };
      for (const group of ['Light','Medium','Dark']) for (const index of [1,2,3,4,5,6,7]) {
        const name='TableStyle'+group+index;
        const sample=button(name,()=>{tools.app.popups.closeAll();dispatch(patchTable({name}))});
        const accent=['#60666b','#4482ba','#ce7641','#94989e','#cb9b2f','#5587c7','#56936c'][index-1]!;
        sample.style.setProperty('--table-accent',accent);
        sample.dataset.variant=group;
        sample.onpointerenter=sample.onfocus=()=>tools.app.act(()=>show(name));
        sample.dataset.hint=name;
        sample.setAttribute('aria-pressed',String(name===tableStyle.name));
        sample.replaceChildren(...Array.from({length:12},()=>element('i')));
        panel.append(sample);
      }
      panel.append(preview);
      tools.app.popups.open(anchor,panel);
      tools.app.act(()=>show(stringValue(tableStyle.name)||'TableStyleMedium2'));
    });
    const slicer=tools.action(['插入表格切片器','Insert table slicer'],'list-filter',anchor=>{
      const panel=element('div','menu sheet-table-slicers');
      const choices=records(table.columns).map((col,index)=>{
        const item=input(stringValue(col.name),'','checkbox');
        item.value=String(index);
        panel.append(formField(stringValue(col.name),item));
        return item;
      });
      const submit=button(tools.label(['确定','Insert']),()=>{
        const commands=choices.filter(item=>item.checked).map((item,index)=>command('insertTableSlicer',{
          tableId:table.id,caption:stringValue(records(table.columns)[Number(item.value)]?.name),field:Number(item.value),
          cell:sheetColumn(Math.min(16384,(tableBounds?.end.column??1)+2+3*index))+(tableBounds?.start.row??1)}));
        tools.app.popups.closeAll();
        dispatch(runFilters(commands));
      },undefined,'primary-button');
      submit.disabled=true;
      panel.onkeydown=event=>{if(event.key==='Enter'){event.preventDefault();submit.click()}};
      panel.onchange=()=>{submit.disabled=!choices.some(item=>item.checked)};
      panel.append(submit);
      tools.app.popups.open(anchor,panel);
    },{disabled:!filterRef});
    const analyze=tools.action(['用透视表汇总','Summarize with PivotTable'],'table-properties',anchor=>{
      if (target) dataTool('pivot',anchor,{...target,range:tableArea,ranges:[tableArea]});
    });
    const totalsShown = table.totalsRowShown === true;
    tabs.push({ ...tools.tab('table', ['表格设计', 'Table design'],
      tools.group(['属性', 'Properties'],tableName,
        tools.form(['表格名称', 'Table name'], 'pencil', [field('name', ['表名', 'Table name'], stringValue(table.name))],
          values => command('updateTable', { tableId: table.id, name: values.name })),
        tools.action(['调整表格范围','Resize table'],'scan',anchor=>{
          const panel=element('div','menu form-popover');
          const form=element('form');
          const entry=input(tools.label(['表格范围','Table range']),stringValue(table.range));
          const submit=element('button','primary-button',tools.label(['确定','Apply']));
          submit.type='submit';
          const status=element('small');
          status.setAttribute('role','status');
          const explain=()=>{
            const area=sheetRange(entry.value.trim());
            const valid=area && tableBounds && area.start.row===tableBounds.start.row &&
              area.end.column>=tableBounds.start.column && area.start.column<=tableBounds.end.column &&
              area.end.row>=area.start.row+Number(headerShown)+Number(totalsShown);
            submit.disabled=!valid;
            status.textContent=(valid?'':tools.label(['范围无效。','Invalid range. ']))+
              tools.label(['起始行需保持在第 '+tableBounds?.start.row+' 行，与原表重叠并保留数据行。',
                'Keep the first row at '+tableBounds?.start.row+', overlap the original table and retain a data row.']);
          };
          entry.oninput=explain;
          form.append(formField(tools.label(['表格范围','Table range']),entry),gridPickButton(tools.app,panel,entry,formulaTools.pick),status,submit);
          form.onsubmit=event=>{
            event.preventDefault();
            if(submit.disabled || selected()?.sheet!==sheetId)return;
            tools.app.act(async()=>{
              await tools.dispatch(tableCommand('resize',{range:entry.value.trim()}));
              if(panel.isConnected)tools.app.popups.close();
            });
          };
          panel.append(form);
          explain();
          tools.app.popups.open(anchor,panel);
          entry.select();
        }),
        tools.command(['表头行', 'Header row'], 'panel-top', tableCommand('header', { show: !headerShown }), { pressed: headerShown }),
        tools.command(['汇总行', 'Total row'], 'panel-bottom', tableCommand('totals', { show: !totalsShown, label:tools.label(['汇总','Total']) }), { pressed: totalsShown })),
      tools.group(['表格样式选项','Table style options'],option('showFirstColumn',['第一列','First column']),
        option('showLastColumn',['最后一列','Last column']),option('showRowStripes',['镶边行','Banded rows']),
        option('showColumnStripes',['镶边列','Banded columns']),gallery,toggleFilter()),
      tools.group(['分析','Analyze'],analyze,slicer,
        tools.action(['删除重复项','Remove duplicates'],'list-filter',anchor=>{
          if(target)dataTool('remove',anchor,{...target,range:tableArea,ranges:[tableArea]});
        }),
        tools.command(['表格列筛选全部显示','Clear table filter'],'filter-x',runFilters(filterActions(true)))),
      tools.group(['表格列', 'Table columns'],
        tools.form(['重命名当前列', 'Rename current column'], 'pencil', [field('name', ['列名', 'Column name'], stringValue(tableColumnInfo?.name))],
          values => tableCommand('rename-column', { column: tableColumn, name: values.name })),
        tools.form(['计算列公式', 'Calculated column formula'], 'function-square', [field('formula', ['公式', 'Formula'],
          stringValue(object(tableColumnInfo?.calculatedColumnFormula).text))], values => tableCommand('column-formula',
          { column: tableColumn, formula: values.formula })),
        tools.menu(['转换为普通范围', 'Convert to range'], 'table-2', [
          tools.item(['保留单元格并转换', 'Keep cells and convert'], tableCommand('convert')),
        ], false, 'position'))), contextual: true });
  }
  if (currentSparkline?.id) {
    tabs.push({ ...tools.tab('sparkline', ['迷你图','Sparkline'],
      tools.group(['类型','Type'],...sparklineTypes.map(([type,caption]) => tools.action(caption,
        type === 'line' ? 'chart-no-axes-combined' : 'chart-no-axes-column', () => {
          const selection = selected();
          if (!selection) return;
          const group = sparklineFor(selection);
          if (group.id && group.type !== type) dispatch(command('setSparklineType', { sheetId:selection.sheet, groupId:group.id, type }));
        },{pressed:currentSparkline.type === type,disabled:sheetProtected})))),contextual:true });
  }
  if (drawing?.slicer) {
    const source=object(drawing.slicer);
    const box=object(drawing.anchor);
    const cm=(value:unknown,initial:number)=>String(Number((numeric(value)*2.54/96||initial).toFixed(2)));
    const slicerWidth=cm(box.width,5.07),slicerHeight=cm(box.height,6.22);
    tabs.push({...tools.tab('slicer',['切片器选项','Slicer options'],tools.group(['切片器设置','Slicer settings'],
      tools.action([stringValue(source.field)+' · '+stringValue(source.name),stringValue(source.field)+' · '+stringValue(source.name)],
        'table-properties',()=>{}, {disabled:true}),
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
        const actions=[command('editSlicer',{name:source.name,caption:values.caption,columns:Number(values.columns),
          showCaption:values.show==='yes',style:values.style,descending:values.sort==='desc',buttonWidth:Number(values.buttonWidth),
          height:Number(values.height),missingMode:values.missingMode,cachePart:source.cachePart})];
        if(values.objectHeight!==slicerHeight||values.objectWidth!==slicerWidth)actions.push(command('setDrawingAnchor',{drawingId:drawing.id,
          anchor:{kind:'oneCell',from:box.from,width:Number(values.objectWidth)*96/2.54,height:Number(values.objectHeight)*96/2.54}}));
        return runFilters(actions)!;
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
    const changeType = plots.length === 1 && ['bar', 'horizontalBar', 'line', 'area', 'pie', 'radar'].includes(type);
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
    const legendOption = ({ bottom: 'b', top: 't', left: 'l', right: 'r' } as Record<string, string>)[legend] ?? 'none';
    const firstLabels = object(chartSeries[0]?.dataLabels);
    const priorError = records(chartSeries[0]?.errorBars).find(error => error.type === 'fixedVal' && error.direction === 'y');
    const nextChartSheetName=()=>{
      const stem=tools.label(['图表','Chart']);
      const names=new Set(sheets.map(item=>stringValue(item.name).toLowerCase()));
      let ordinal=1;
      while (names.has((stem+' '+ordinal).toLowerCase())) ordinal++;
      return stem+' '+ordinal;
    };
    const chartTools = [
      ...(drawing.chart ? [tools.form(['移到图表工作表','Move to chart sheet'],'move',[
        field('name',['图表工作表名','Chart sheet name'],nextChartSheetName()),
      ],sheetProtected || structureLocked ? undefined : values=>command('moveChartToSheet',{drawingId:id,name:(values.name ?? '').trim()}))] : []),
      ...(plots.length && !chart.pivotSource ? [tools.command(['刷新图表数据','Refresh chart data'],'refresh-cw',
        sheetProtected ? undefined : command('refreshChartCaches',{drawingId:id}))] : []),
      ...(changeType ? [tools.form(['更改图表类型', 'Change Chart Type'], 'chart-column', [
        field('type', ['图表类型', 'Chart type'], type, 'text', chartTypes.filter(([id]) => id !== 'scatter' && !(id === 'pie' && series.length > 1))),
      ], values => command('setChartType', { drawingId: id, chartType: values.type }))] : []),
      ...(axis && !chart.pivotSource ? [tools.form(['类别轴类型', 'Horizontal axis type'], 'move-horizontal', [
        field('type', ['轴类型', 'Axis type'], stringValue(axis.type), 'text', categoryAxes),
      ], values => command('setChartCategoryAxis', { drawingId: id, categoryAxis: values.type }))] : []),
      ...(trendSeries.length ? [tools.form(['线性趋势线', 'Linear trendline'], 'chart-no-axes-combined', [
        seriesField(trendSeries),
        field('equation', ['显示公式', 'Show equation'], records(trendSeries[0]?.trendlines).some(item => item.displayEquation === true) ? 'yes' : 'no', 'text', yesNo),
      ], values => command('setChartTrendline', { drawingId: id, seriesIndex: Number(values.series), displayEquation: values.equation === 'yes' }))] : []),
    ];
    const axisTools = chartSeries.length && valueAxes.length ? [
      tools.form(['系列坐标轴', 'Series axis'], 'chart-combo', [seriesField(chartSeries), field('axis', ['坐标轴', 'Axis'], 'primary', 'text', valueAxis)],
        values => command('setChartSecondaryAxis', { drawingId: id, seriesIndex: Number(values.series), secondary: values.axis === 'secondary' })),
      ...valueAxes.map(axis => {
        const caption: Caption = axis.position === 'right' ? ['次数值轴范围', 'Secondary value-axis bounds'] : ['数值轴范围', 'Value-axis bounds'];
        return tools.form(caption, 'move-vertical', [
          field('minimum', ['最小值（空白为自动）', 'Minimum (blank for automatic)'], axis.minimum === undefined ? '' : String(axis.minimum), 'number'),
          field('maximum', ['最大值（空白为自动）', 'Maximum (blank for automatic)'], axis.maximum === undefined ? '' : String(axis.maximum), 'number'),
        ], values => command('setChartAxisScale', { drawingId: id, axisId: stringValue(axis.id),
          minimum: numberOrAuto(values.minimum), maximum: numberOrAuto(values.maximum) }));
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
    const openChart=(anchor:HTMLElement,mode:'data'|'layout'|'styles'|'format')=>
      sheetChartOptions(tools.app,anchor,mode,drawing,dataRef,byRows,canReshape,formulaTools.pick,changes=>{
        const entries=changes.map(({kind,...settings})=>command(String(kind),{drawingId:id,...settings}));
        return tools.dispatch(entries.length===1?entries[0]!:{kind:'document.batch',commands:entries});
      });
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
    if (formControl.kind === 'checkbox') {
      tabs.push({...tools.tab('drawing',['表单控件','Form control'],tools.group(['绑定','Binding'],
        tools.form(['绑定返回值单元格','Link return-value cell'],'link',[
          field('target',['返回值单元格','Return-value cell'],stringValue(formControl.linkedCell)),
        ],sheetProtected ? undefined : values => command('setFormControlLink',{controlId:formControl.id,linkedCell:values.target})))),contextual:true});
      return tabs;
    }
    const graphicTools = [
      ...(attachment ? [tools.action(['下载附件','Download attachment'],'download',()=> {
        if(sheetId) tools.app.act(()=>view.sheetAttachment(sheetId,stringValue(id)));
      })] : []),
      ...(picture ? [tools.action(['替换图片', 'Replace picture'], 'image', control =>
        view.file(['选择替换图片', 'Choose replacement picture'], control, ['png','jpeg','jpg','gif'], data =>
          tools.dispatch(command('replaceDrawingImage', { drawingId:id, mimeType:data.mime, dataBase64:data.base64 }))),
        { disabled: sheetProtected }),
        tools.action(['裁剪图片','Crop picture'],'crop', () => cropPicture?.(), { disabled: sheetProtected || !cropPicture })] : []),
      tools.form(['替代文字', 'Alternative text'], 'type', [field('alt', ['描述', 'Description'], stringValue(drawing.alt))],
        sheetProtected ? undefined : values => command('setDrawingAlternativeText', { drawingId:id, alt:values.alt ?? '' })),
    ];
    tabs.push({ ...tools.tab('drawing', drawing.chart ? ['图表格式', 'Chart format'] : picture
      ? ['图片格式', 'Picture format'] : attachment ? ['附件格式','Attachment format'] : ['绘图格式', 'Drawing format'],
      tools.group(['绘图对象', 'Drawing object'], ...graphicTools),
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
  }
  return tabs;
}
