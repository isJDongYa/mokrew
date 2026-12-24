import type { WorkbookDisplayWindow } from './workbookTarget.js';
import { resolveChartExclusions } from '../spreadsheet/chartFilter.js';
import { chartUnionValues } from '../ast/chartSources.js';
import { cellAt } from '../ast/gridIndex.js';
import { planWorksheetRecords } from '../ast/worksheetRecords.js';
import { manualCalculationPending } from '../spreadsheet/formulaSnapshot.js';
import type { DocumentFields } from '@mokrew/contracts/document-engine';
import type { SheetLayout, SheetMerge, SheetProtectionRanges, SheetView } from '@mokrew/document/sheet-layout';
import { intersectsSheetMerge, sheetAddress, sheetAxes, sheetDrawingHit, sheetColumn, sheetHiddenDimensions, sheetLimits, sheetRange, sheetSplitPanes } from '@mokrew/document/sheet-layout';
import { pageObjects, printExtent } from '../ast/pageObjects.js';
import { parseXlsxHeaderFooterContent } from '../spreadsheet/worksheetPrint.js';
import { createSheetPrintLayout, createSheetSelectionImage, headerSections } from '../ast/printLayout.js';
import { cameraSourceRange } from '../spreadsheet/cameraDrawing.js';
import { availableXlsxCellStyles } from '../spreadsheet/styles.js';
import { xlsxThemePalette } from '../spreadsheet/theme.js';
import { previewCellStyle, tableStyleSample } from '../preview/spreadsheet.js';
import { projectXlsxMerges } from '../ast/mergedRanges.js';
import { describeXlsxMergeRange } from '../spreadsheet/mergedCellEditor.js';
import { projectXlsxWorksheetOutline } from '../spreadsheet/worksheetOutline.js';
import { cellFormulaBar } from '../spreadsheet/formulaPresentation.js';
import { planAutoSum } from '../ast/autoSum.js';
import { formulaSnapshot, formulaContextKey, formulaIssue, previewFormula, type FormulaIssue } from '../spreadsheet/formulaSnapshot.js';
import { authorizedPreviewCell,formulaRestricted } from '../ast/protectionView.js';
import { readXlsxFormulaAudit } from '../ast/formulaAudit.js';
import { projectXlsxNumberFormatRows, readXlsxNumberFormatPreview, sheetNumberFormatRanges, xlsxNumberFormatSource } from '../ast/numberFormatView.js';
import { projectImplicitXlsxRowHeights } from '../spreadsheet/layoutMetrics.js';
import { projectXlsxConditionalRows } from '../ast/conditionalView.js';
import { planXlsxAstFill } from '../ast/selectionFill.js';
import { readXlsxSpelling } from '../ast/spellingView.js';
import { planXlsxFormulaFreeze } from '../ast/formulaFreeze.js';
import { readXlsxSolver } from '../ast/solverView.js';
import { readXlsxWhatIf } from '../ast/whatIfAnalysis.js';
import { readXlsxFormulaGroup } from '../spreadsheet/formulaGroupEditor.js';
import { searchXlsxWorkbook } from '../ast/searchView.js';
import { readForeignClipboardSource } from '../ast/foreignClipboard.js';
import { planXlsxWorksheetSplit } from '../ast/selectionSplit.js';
import { xlsxColumnEntries, xlsxPainterTargets, selectionRanges, copyXlsxSelection, locateXlsxSelection, planXlsxSelectionEdit, suggestXlsxSelectionRange, summarizeXlsxSelection, xlsxSelectionDataEdge,
  summarizeXlsxSelectionStyles, xlsxSelectionTransferConflicts } from '../ast/selectionView.js';
import { xlsxFilterChoices, xlsxFilterRgb, xlsxFilterVisibility, xlsxSortPalette } from '../ast/worksheetFilters.js';
import { offlineFormulaSources } from '../spreadsheet/offlineFormulaSources.js';
import { calculateXlsxModel, formulaText } from '../spreadsheet/formulaCalculation.js';
import { formulaXlsxHyperlink } from '../spreadsheet/hyperlink.js';
import type { XlsxFormulaEnvironment } from '../spreadsheet/formulaInformation.js';
import { readXlsxRevisionHistory, xlsxRevisionSummary } from '../ast/revisionHistoryView.js';
import { readXlsxPivotMetadata, readXlsxSlicerDrawing, readXlsxTimelineDrawing, xlsxPivotOutline } from '../ast/pivotMetadataView.js';
import type { XlsxPivotMetadata } from '../ast/pivotMetadataView.js';
import { xlsxPivotPresentation } from '../ast/pivotPresentation.js';
import type { XlsxWorkbookRevisionHistory } from '../spreadsheet/revisionHistory.js';

type FormulaCacheState = { state:'cached'|'pending'; sources: string[] };
type FormulaProjection = {hyperlinks:Map<string,string>; shared:Map<string,string>; offline:Map<string,FormulaCacheState>; issues:Map<string,FormulaIssue>};
interface Cell { ref: string; row: number; column: number; value?: unknown; rawValue?: unknown; textKind?: string; formula?: string; formulaBarValue?: string;
  dataType?: {icon?:{visible:boolean}}; offlineFormula?: FormulaCacheState; style?: DocumentFields; styleId?: number | string; occupied?: boolean; hyperlink?: ReturnType<typeof formulaXlsxHyperlink> }
interface NumberFormatRange {
  range: { start: { row: number; column: number }; end: { row: number; column: number } };
  format: { source: string };
}
type Drawing = DocumentFields & { control?: DocumentFields; chart?: DocumentFields & { plots?: (DocumentFields & { series?: DocumentFields[] })[] } };
interface Row { index: number; cells: Cell[] }
interface PreviewSheet {
  id: string;
  maxRow?: number;
  maxColumn?: number;
  layout?: SheetLayout;
  rows: Row[];
  printSettings?: Parameters<typeof createSheetPrintLayout>[0]['printSettings'];
  merges?: SheetMerge[];
  tables?: unknown[];
  ignoredErrors?: unknown[];
  drawings?: Drawing[];
  sparklineGroups?: (DocumentFields & { sparklines: { id: string; targetCell: string; dataFormula?: string }[] })[];
  tabColor?: DocumentFields;
  backgroundResourceId?: string;
  tabColorRgb?: string;
  review?: { classicComments?: { ref: string; text: string; author?: string }[];
    conversations?: { reference: string; messages: { text: string }[] }[] };
  protection?: unknown;
}
interface Sheet { id: string; name: string; sheetId?: number; state?: string; kind?: string; partPath?: string }
interface WorkbookAst {
  metadataCatalog?: {richValues?:unknown};
  columnDigitWidth: number;
  conditionalStyles: readonly ReturnType<typeof import('../spreadsheet/styles.js').resolveXlsxDifferentialFormat>[];
  sharedStrings?: { text?: string; kind?: string; phoneticRuns?: readonly {text:string}[] }[];
  textResources?: import('../spreadsheet/styles.js').StyleResources;
  workbook: import('../spreadsheet/calculationTypes.js').CalendarWorkbook & {
    sheets: Sheet[];
    views?: { activeTab?: number }[];
    identity?: string;
    revisionHistory?: XlsxWorkbookRevisionHistory;
    advancedData?: XlsxPivotMetadata & {queryTables?:unknown[]};
    externalReferences?:unknown[]; connections?:unknown[];
    security?: { protection: DocumentFields };
    documentProperties?: DocumentFields;
    customWorkbookViews?: DocumentFields[];
    properties: { dateSystem: '1900' | '1904' };
    calculation?: { mode?: string; calculationCompleted?:boolean };
    definedNames?: { name: string; scope: { sheetId?: string }; formula: string; type: string; hidden?: boolean; comment?:string }[];
  };
  worksheets: Map<string, import('../spreadsheet/calculationTypes.js').CalculationSheet & { drawings?:{id:string;name?:string;hidden?:boolean;camera?:{source:string}}[];tables?:{id:string;numericId:number;columns:{id:number;name:string}[];
    filter?:{reference:string;columns:{columnId:number;criteria?:unknown}[]}}[]; name?:string; properties?: { fitToPage?: boolean; autoPageBreaks?: boolean; summaryBelow?: boolean; summaryRight?: boolean }; columnRanges: SheetLayout['columns'];
    rows: { index: number; height?: number; hidden?: boolean; customFormat?:boolean; styleIndex?:number }[];
    cells: { reference: string; row: number; column: number; formula?: { kind: string; role?:string }; formulaMembership?: unknown; content?: {kind:string;value?:unknown} }[];
    cellPresentations?: Map<string,{ effectiveStyleIndex:number; resolvedStyle?:{protection?:{locked?:boolean;hidden?:boolean};numberFormat?:{code?:string}} }>; format?: SheetLayout & { customHeight?:boolean }; views?: SheetView[];
    layout?: {normalFont?:{name?:string;size?:number;bold?:boolean;italic?:boolean}};
    autoFilter?: DocumentFields & {reference?: string; columns: readonly {criteria?: {kind: string; differentialFormatId?: number; cellColor?: boolean}}[]};
    filterVisibility?: { manual: ReadonlySet<number>; excluded: ReadonlySet<number>; unattributed: ReadonlySet<number> };
    sortState?: DocumentFields; conditionalFormattingRules?: import('../spreadsheet/cellPresentation.js').Rule[]; dataValidations?: unknown[]; dataValidationCollections?: DocumentFields; opaqueSource?: boolean;
    customProperties?: DocumentFields[]; customViews?: DocumentFields[]; protection?: DocumentFields; protectedRanges?: SheetProtectionRanges;
    mergedRanges?: { reference: string; topLeftCell: string; rowCount: number; columnCount: number }[] }>;
  preview: { title?: string; workbook: { sheets: PreviewSheet[] } };
}
const cached = new WeakMap<WorkbookAst, Map<string, ReturnType<typeof sheetView>>>();

function addressRange(sheets: readonly Sheet[], source: Sheet | undefined, address: unknown) {
  if (typeof address !== 'string') return;
  const range = sheetRange(address);
  if (!range) return;
  const sheetName = range.sheet?.toLowerCase();
  const fromSheet = sheetName === undefined ? source : sheets.find(sheet => sheet.name.toLowerCase() === sheetName);
  if (fromSheet) return { fromSheet, start: range.start, last: range.end };
}

function chartRange(ast: WorkbookAst, source: Sheet, address: unknown, keepEmpty = false): unknown[] | undefined {
  const range = addressRange(ast.workbook.sheets, source, address);
  if (!range) return;
  const { fromSheet, start, last } = range;
  if ((last.row - start.row + 1) * (last.column - start.column + 1) > 10_000) return;
  const model = ast.worksheets.get(fromSheet.id);
  if (!model || model.opaqueSource) return;
  const width = last.column - start.column + 1;
  const values: unknown[] = Array.from({ length: (last.row - start.row + 1) * width }, () => null);
  for (const cell of model.cells) {
    if (cell.row < start.row || cell.row > last.row || cell.column < start.column || cell.column > last.column) continue;
    values[(cell.row - start.row) * width + cell.column - start.column] = xlsxNumberFormatSource(cell as Parameters<typeof xlsxNumberFormatSource>[0], ast.sharedStrings ?? []);
  }
  if (keepEmpty || values.some(value => value !== null && value !== undefined && value !== '')) return values;
}

function sheetVisibility(ast: WorkbookAst, sheet: Sheet, axes: ReturnType<typeof sheetAxes>) {
  const layouts=new Map([[sheet.id,axes]]);
  return function visibleIndices(formula:unknown):number[]|undefined {
    const source=addressRange(ast.workbook.sheets,sheet,formula);
    if (!source) return;
    const {start,last,fromSheet}=source;
    if ((last.row-start.row+1)*(last.column-start.column+1)>10_000) return;
    let layout=layouts.get(fromSheet.id);
    if (!layout) {
      const native=ast.worksheets.get(fromSheet.id);
      if (!native || native.opaqueSource) return;
      layout=sheetAxes({rows:native.rows.map(row=>({row:row.index,hidden:row.hidden,height:row.height})),columns:native.columnRanges});
      layouts.set(fromSheet.id,layout);
    }
    const indices:number[]=[];
    for(let row=start.row;row<=last.row;row++) if (layout.rows.size(row)>0) {
      for(let col=start.column;col<=last.column;col++) if (layout.columns.size(col)>0) {
        indices.push((row-start.row)*(last.column-start.column+1)+col-start.column);
      }
    }
    return indices;
  };
}

function sheetDrawings(ast: WorkbookAst, sheet: Sheet, drawings: Drawing[], visibleIndices: ReturnType<typeof sheetVisibility>): Drawing[] {
  return drawings.map(drawing => {
    if (drawing.slicerName) {
      const catalog=ast.workbook.advancedData;
      const link=catalog?.pivotLinks?.slicers.find(item=>item.kind==='table'&&item.views.some(view=>
        view.sheetPart===sheet.partPath&&view.name===drawing.slicerName));
      const view=link?.views.find(item=>item.sheetPart===sheet.partPath&&item.name===drawing.slicerName);
      const source=ast.worksheets.get(sheet.id);
      const table=source?.tables?.find(item=>item.numericId===link?.tableId);
      const columnId=table?.columns.findIndex(item=>item.id===link?.tableColumn)??-1;
      if (link && view && table?.filter && source && columnId>=0) {
        const choices=(worksheet:unknown)=>xlsxFilterChoices(worksheet as Parameters<typeof xlsxFilterChoices>[0],columnId,ast.sharedStrings??[],ast.conditionalStyles,
          ()=>undefined,ast.workbook.properties.dateSystem,table.id,ast as typeof ast & Parameters<typeof xlsxFilterChoices>[7]).choices as {key:string;label:string;selected:boolean;count:number}[];
        const visible=new Set(choices(source).filter(item=>item.count>0).map(item=>item.key.toLocaleLowerCase('und')));
        const all=choices({...source,tables:[{...table,filter:{...table.filter,columns:table.filter.columns.filter(col=>col.columnId===columnId)}}]});
        const items=all.map((item,index)=>({...item,index,value:item.label||null,noData:!visible.has(item.key.toLocaleLowerCase('und'))}));
        items.sort((a,b)=>a.label.localeCompare(b.label,undefined,{numeric:true})*(view.descending?-1:1));
        if (link.missingMode==='showItemsWithDataAtTop') items.sort((a,b)=>Number(a.noData)-Number(b.noData));
        return {...drawing,slicer:{...view,items,cachePart:link.partPath,tableId:table.id,columnId,field:table.columns[columnId]!.name,
          reference:table.filter.reference,selectable:true,missingMode:link.missingMode}};
      }
      return {...drawing,slicer:readXlsxSlicerDrawing(catalog,sheet.partPath,drawing.slicerName)};
    }
    if (drawing.timelineName) return {...drawing,timeline:readXlsxTimelineDrawing(ast.workbook.advancedData,sheet.partPath,drawing.timelineName,ast.workbook.sheets)};
    if (!drawing.chart) return drawing;
    const chart = drawing.chart;
    const values = (formula: unknown, cache: unknown) => chart.pivotSource && Array.isArray(cache) && cache.length
      ? cache : chartRange(ast, sheet, formula, true)
        ?? (chart.unionHint?undefined:chartUnionValues(ast as unknown as Parameters<typeof chartUnionValues>[0],sheet.id,formula))
        ?? cache;
    const titleSource = chart.titleSource as DocumentFields | undefined;
    const currentTitle = chartRange(ast,sheet,titleSource?.formula,true);
    const title = currentTitle ? currentTitle[0] : titleSource?.value ?? chart.title;
    const {unionHint,...display}=chart;
    const exclusions=Array.isArray(chart.hiddenCategories)?chart.hiddenCategories:[];
    const selected=Array.isArray(unionHint)&&chart.plotVisibleOnly!==false?
      resolveChartExclusions(exclusions,unionHint,(f:string)=>values(f,undefined),visibleIndices(unionHint[0]?.full)):exclusions;
    return { ...drawing, chart: { ...display,...(unionHint?{hiddenCategories:selected}:{}),
      title: title == null ? undefined : String(title),
      seriesLegend: Boolean(chart.legend),
      themeFont:ast.textResources?.theme?.fonts.major.latin, themeEffect:ast.textResources?.theme?.formatScheme.name,
      themeColors: ast.textResources?.theme && Object.fromEntries(Object.entries(ast.textResources.theme.colors)
        .map(([key,c])=>[key,'#'+c.rgb.slice(-6)])),
      workbookDateSystem: ast.workbook.properties.dateSystem,
      plots: chart.plots?.map(plot=>({...plot,series:plot.series?.map(series=>{
        const unmasked=chart.pivotSource||chart.plotVisibleOnly===false?undefined:visibleIndices(series.valueFormula??series.yFormula);
        const rawValues=values(series.valueFormula??series.yFormula,series.yValues??series.values);
        const labels=values(series.categoryFormula??series.xFormula,series.xValues??series.categories);
        const raw=!series.categoryFormula&&!series.xFormula&&(!Array.isArray(labels)||!labels.length)&&Array.isArray(rawValues)
          ? rawValues.map((_,i)=>i+1) : labels;
        const indices=unmasked??(Array.isArray(rawValues)?rawValues.map((_,i)=>i):[]);
        const excluded=new Set(selected);
        const mask=excluded.size?indices.filter(i=>!excluded.has(i)):unmasked;
        const seriesValues=(formula:unknown,cache:unknown)=>{
          const raw=values(formula,cache);
          return mask && Array.isArray(raw)?mask.map(i=>raw[i]??null):raw;
        };
        const remap=chart.pointIndicesAreVisible&&mask&&series.pointColors?
          Object.fromEntries(Object.entries(series.pointColors).map(([i,v])=>[mask[Number(i)]??i,v])):undefined;
        return {...series,...(mask?{sourceIndices:mask}:{}),...(remap?{pointColors:remap}:{}),
          ...(Array.isArray(chart.hiddenSeries)&&chart.hiddenSeries.includes(series.index)?{hidden:true}:{}),
          availableIndices:indices,rawCategories:raw,rawValues,
          categories:seriesValues(series.categoryFormula,series.xFormula?series.categories:raw), values:seriesValues(series.valueFormula,series.values),
          xValues:seriesValues(series.xFormula,series.xValues),yValues:seriesValues(series.yFormula,series.yValues)};
      })})),
    } };
  });
}
// A defined name can point at a local vector. Resolve its current AST
// definition, with worksheet scope taking precedence over workbook scope.
// Preserve arbitrary formula and external references without executing them.
function sparklineRange(ast: WorkbookAst, sheet: Sheet, reference: unknown) {
  if (typeof reference !== 'string') return;
  let formula = reference;
  if (!sheetRange(formula)) {
    const split = formula.lastIndexOf('!');
    const name = formula.slice(split + 1).toLowerCase();
    const scope = split < 0 ? sheet : addressRange(ast.workbook.sheets, sheet, formula.slice(0, split + 1) + 'A1')?.fromSheet;
    if (!scope) return;
    const matches = ast.workbook.definedNames?.filter(item => item.name.toLowerCase() === name);
    const entry = matches?.find(item => item.scope.sheetId === scope.id) ?? matches?.find(item => !item.scope.sheetId);
    if (!entry) return;
    formula = entry.formula;
    const range = sheetRange(formula);
    if (range && !range.sheet && scope.id !== sheet.id)
      formula = "'" + scope.name.replaceAll("'", "''") + "'!" + formula.replace(/^=/u, '');
  }
  const vector = sheetRange(formula);
  if (vector && (vector.start.row === vector.end.row || vector.start.column === vector.end.column)) return formula;
}

function sheetSparklines(ast: WorkbookAst, sheet: Sheet, values: PreviewSheet['sparklineGroups'], visibleIndices: ReturnType<typeof sheetVisibility>) {
  return (values ?? []).flatMap(({ sparklines, ...group }) => {
    const dates = group.dateAxis === true ? chartRange(ast, sheet, sparklineRange(ast, sheet, group.dateAxisFormula), true) : undefined;
    const samples = sparklines.map(sparkline => {
      const formula = sparklineRange(ast, sheet, sparkline.dataFormula);
      const raw = chartRange(ast, sheet, formula, true) ?? [];
      // Dates are shared by the group but each source may hide different
      // positions. Apply the source mask to both arrays before computing scales.
      const mask = group.displayHidden === true || !raw.length ? undefined : visibleIndices(formula);
      return { ...sparkline, target: sheetAddress(sparkline.targetCell), group,
        values: mask ? mask.map(i => raw[i]) : raw,
        ...(dates ? { dates: mask ? mask.map(i => dates[i] ?? null) : dates } : {}) };
    });
    let min = Infinity, max = -Infinity;
    for (const item of samples) for (const raw of item.values) {
      const value = typeof raw === 'number' ? (group.type === 'stacked' ? Math.sign(raw) : raw)
        : group.displayEmptyCellsAs === 'zero' ? 0 : undefined;
      if (value === undefined) continue;
      min = Math.min(min, value); max = Math.max(max, value);
    }
    return samples.map(sample => ({ ...sample,
      ...(Number.isFinite(min) ? { groupMinimum: min, groupMaximum: max } : {}) }));
  });
}
import { XlsxRowPages } from '../ast/rowPages.js';
import { rowOffset } from '../ast/gridIndex.js';

class IndexedViewRows extends Map<number,Row> {
  constructor(private pages:XlsxRowPages,private source:Row[]){ super(); }
  override get(index:number){
    const at=rowOffset(this.pages.rows,index);
    return this.pages.number(at)===index?this.source[at]:undefined;
  }
  override has(index:number){return !!this.get(index);}
}

function sheetView(ast: WorkbookAst, sheet: Sheet, metrics: unknown, formula: ReturnType<typeof workbookFormulaProjection>, sourcePath?: string) {
  const preview = ast.preview.workbook.sheets.find(source => source.id === sheet.id);
  const model = ast.worksheets.get(sheet.id);
  const pages=model && 'pages' in model && model.pages instanceof XlsxRowPages ? model.pages : undefined;
  const rowEntries = new Map((!model || model.opaqueSource ? preview?.layout?.rows ?? [] : []).map(row => [row.row, row]));
  if(pages?.filter) {
    for (const row of pages.rows) if(pages.hidden(row.index)) rowEntries.set(row.index,{row:row.index,hidden:true});
  }
  if(!pages) for (const row of model?.rows ?? []) rowEntries.set(row.index, {
    row: row.index, height: row.height, hidden: row.hidden,
  });
  const layout: SheetLayout = {
    ...preview?.layout,
    defaultRowHeight: model?.format?.defaultRowHeight ?? preview?.layout?.defaultRowHeight,
    defaultColumnWidth: model ? model.format?.defaultColumnWidth : preview?.layout?.defaultColumnWidth,
    baseColumnWidth: model?.format?.baseColumnWidth ?? preview?.layout?.baseColumnWidth ?? 8,
    columnDigitWidth: ast.columnDigitWidth,
    rows: [...rowEntries.values()],
    columns: model?.columnRanges ?? preview?.layout?.columns,
  };
  const ranges: NumberFormatRange[] = sheetNumberFormatRanges(ast, sheet.id);
  const sourceRows: Row[] = preview?.rows ?? [];
  const numberRows: Row[] = model && !pages ? projectXlsxNumberFormatRows(ast, model, sourceRows, ranges) : sourceRows;
  const paintedRows: Row[] = pages ? sourceRows : projectXlsxConditionalRows(ast, model!, numberRows);
  const view = model?.views?.[0];
  const visible = view?.showDataTypeIcons ?? true;
  let hasDataTypeIcons = false;
  const displayRows = pages || (!formula && !ast.metadataCatalog?.richValues && !model?.protection?.sheet) ? paintedRows : paintedRows.map(row => {
    const cells = row.cells.map(cell => {
      const dataType = cell.dataType;
      if (dataType?.icon) {
        hasDataTypeIcons = true;
        if (dataType.icon.visible !== visible)
          cell = { ...cell, dataType: { ...dataType, icon: { ...dataType.icon, visible } } };
      }
      if (formulaRestricted(model,cell.ref))return authorizedPreviewCell(model,cell);
      if (!formula) return cell;
      const key = sheet.id + '!' + cell.ref;
      const target = formula.hyperlinks.get(key);
      const hyperlink = !cell.hyperlink && target ? formulaXlsxHyperlink(target, sourcePath) : undefined;
      const offlineFormula = formula.offline.get(key);
      const issue = formula.issues.get(key);
      const member = formula.shared.get(key);
      const entry = member ?? (cell.formula && cell.formulaBarValue?.startsWith('=') ? cell.formulaBarValue.slice(1) : undefined);
      const kind = member ? 'shared' : entry?.includes(':') && model ? cellAt(model.cells,cell)?.formula?.kind : undefined;
      const editable = entry ? cellFormulaBar(entry,kind) : undefined;
      return hyperlink || offlineFormula || issue || editable && editable!==cell.formulaBarValue
        ? { ...cell, ...(hyperlink?{hyperlink}:{}), ...(offlineFormula?{offlineFormula}:{}),
            ...(issue?{calculationIssue:issue}:{}), ...(member?{formula:member}:{}), ...(editable?{formulaBarValue:editable}:{}) } : cell;
    });
    return { ...row, cells };
  });
  const rows = pages ? displayRows : displayRows.filter(row => row.cells.length).slice().sort((a, b) => a.index - b.index);
  if(!pages) for (const [row, height] of projectImplicitXlsxRowHeights(model!, rows, ast.columnDigitWidth, metrics)) {
    rowEntries.set(row, { ...rowEntries.get(row), row, height });
  }
  layout.rows = [...rowEntries.values()];
  const merges: SheetMerge[] = model?.mergedRanges ? projectXlsxMerges(model.mergedRanges) : preview?.merges ?? [];
  const axes = sheetAxes(layout);
  const visibleIndices = sheetVisibility(ast, sheet, axes);
  const sparklines = sheetSparklines(ast, sheet, preview?.sparklineGroups, visibleIndices);
  const sparkLimits = sparklines.reduce((limit, line) => ({ row: Math.max(limit.row, line.target?.row ?? 0),
    column: Math.max(limit.column, line.target?.column ?? 0) }), { row: 1, column: 1 });
  const maxRow = merges.reduce((last, merge) => Math.max(last, merge.endRow), Math.max(sparkLimits.row, preview?.maxRow ?? 0, rows.at(-1)?.index ?? 0));
  const lastColumn = pages?.last ?? rows.reduce((last, row) => Math.max(last, row.cells.at(-1)?.column ?? 0), Math.max(1, preview?.maxColumn ?? 0));
  const maxColumn = merges.reduce((last, merge) => Math.max(last, merge.endColumn), Math.max(lastColumn, sparkLimits.column));
  const filterVisibility = !pages && model && (model.autoFilter || model.filterVisibility || preview?.tables?.length) ? xlsxFilterVisibility(model) : undefined;
  const manualHiddenRows = filterVisibility ? [...filterVisibility.manual] : undefined;
  const autoFilter = model?.autoFilter && { ...model.autoFilter, columns:model.autoFilter.columns.map(column => {
    const { criteria } = column;
    const color = criteria?.kind === 'color' && criteria.differentialFormatId !== undefined
      ? xlsxFilterRgb(ast.conditionalStyles[criteria.differentialFormatId]!,criteria.cellColor !== false)
      : undefined;
    return color ? { ...column, criteria:{ ...criteria,displayColor:'#'+color } } : column;
  }) };
  const usedCell = merges.reduce((index, merge) => ({ row: Math.max(index.row, merge.endRow), column: Math.max(index.column, merge.endColumn) }),
    { row: Math.max(1, rows.at(-1)?.index ?? 0), column: pages?.last ?? rows.reduce((last, row) => Math.max(last, row.cells.at(-1)?.column ?? 0), 1) });
  const byIndex = pages ? new IndexedViewRows(pages,rows) : new Map(rows.map(row => [row.index, row]));
  // Table filter edits can invalidate the criteria without rebuilding the styled preview.
  const tables=(preview?.tables ?? []).map(value=>{
    const previewTable=value as DocumentFields;
    const live=model?.tables?.find(table=>table.id===previewTable.id);
    return live ? {...previewTable,filter:live.filter} : previewTable;
  });
  const normal=model?.layout?.normalFont;
  const ruler=(metrics as {gridRuler?:(face:typeof normal)=>unknown}|undefined)?.gridRuler?.(normal);
  const outline = { ...sheet, layout, maxRow, maxColumn, usedCell, merges, tables,
    gridTypeface:normal ? {name:normal.name,size:normal.size,bold:normal.bold,italic:normal.italic,
      fixedHeight:model?.format?.customHeight,ruler} : undefined,
    tabColor: preview?.tabColor, tabColorRgb: preview?.tabColorRgb, backgroundResourceId: preview?.backgroundResourceId,
    customProperties: model?.customProperties, customViews: model?.customViews,
    hasDataTypeIcons,
    hiddenDrawings:model?.drawings?.filter(d=>d.hidden).map(d=>({id:d.id,name:d.name,hidden:true}))??[],
    drawings: sheetDrawings(ast, sheet, preview?.drawings ?? [], visibleIndices), sparklines, review: preview?.review,
    spills: pages ? [] : model?.cells.flatMap(cell => {
      const formula = cell.formula as { kind: string; range?: { reference: string } } | undefined;
      if (formula?.kind !== 'dynamicArray' || !formula.range) return [];
      const anchor = byIndex.get(cell.row)?.cells.find(item => item.ref === cell.reference);
      return [{ anchor: cell.reference, range: formula.range.reference, blocked: anchor?.textKind === 'error' && anchor.value === '#SPILL!' }];
    }),
    protection: model?.protection, protectedRanges: model?.protectedRanges, printSettings: preview?.printSettings, view, autoFilter, sortState:model?.sortState,
    paneOrigins: view?.pane?.state === 'split' ? sheetSplitPanes(view, axes).panes : undefined,
    ...(filterVisibility?.excluded.size ? {filteredHiddenRows:[...filterVisibility.excluded]} : {}),
    manualHiddenRows, unattributedHiddenRows: filterVisibility ? [...filterVisibility.unattributed] : undefined,
    outlineGroups: projectXlsxWorksheetOutline(pages ? undefined : model), dataValidations: model?.dataValidations, dataValidationCollections: model?.dataValidationCollections,
    ignoredErrors: preview?.ignoredErrors,
    conditionalFormattingRules: model?.conditionalFormattingRules,
    pivotReports: xlsxPivotOutline(ast.workbook.advancedData, sheet.partPath).map(report=>
      report.source?.kind==='external'&&ast.workbook.connections?.some(entry=>{
        const row=entry as DocumentFields;
        return row.connectionId===report.source?.connectionId&&!!row.localSpec&&!row.deleted;
      })?{...report,localQuery:true}:report),
    pivotPresentation: xlsxPivotPresentation(ast.workbook.advancedData, sheet.partPath) };
  const names = ast.workbook.definedNames?.filter(value => value.scope.sheetId === sheet.id) ?? [];
  const area = names.find(value => value.type === 'printArea')?.formula;
  const titles = names.find(value => value.type === 'printTitles')?.formula;
  const bottomTitles = names.find(value=>value.name==='Print_Bottom_Titles')?.formula;
  // Derive item breaks from the report on every projection. Worksheet breaks remain independent.
  const itemBreaks=new Set<number>();
  for (const pivot of ast.workbook.advancedData?.pivotTables??[]) {
    const axis=pivot.rowAxis;
    if (pivot.sourcePart!==sheet.partPath || !pivot.location || !axis || axis.fields.length!==1 ||
        !pivot.fields?.[axis.fields[0]!]?.insertPageBreak) continue;
    const start=sheetRange(pivot.location.reference)?.start;
    if (!start) continue;
    let first=true;
    for (const [index,item] of (axis.items??[]).entries()) {
      if (item.kind!=='data') continue;
      if (!first) itemBreaks.add(start.row+(pivot.location.firstDataRow??1)+index-1);
      first=false;
    }
  }
  const prior=preview?.printSettings;
  const settings=itemBreaks.size ? {...prior,rowBreaks:{breaks:[...(prior?.rowBreaks?.breaks??[]),
    ...[...itemBreaks].map(position=>({position,manual:true}))]}} : prior;
  const printSource = {...outline,...(!area&&printExtent(axes,outline)),notes:preview?.review?.classicComments,rightToLeft:outline.view?.rightToLeft===true,printSettings:settings,
    fitToPage:model?.properties?.fitToPage ?? false,autoPageBreaks:model?.properties?.autoPageBreaks ?? true,area,titles,bottomTitles};
  function print(selection?: string, image = false) {
    const source = {...printSource,area:selection ?? area,titles:selection ? undefined : titles,bottomTitles:selection?undefined:bottomTitles};
    if (image && selection) return createSheetSelectionImage(source, selection, outline.view?.showGridLines !== false);
    return createSheetPrintLayout(source);
  }
  function printBreakPreview(request: DocumentFields) {
    const {axis,source,target,first,last} = request;
    if (!settings || printSource.fitToPage || (axis!=='row' && axis!=='column') ||
      [source,target,first,last].some(value=>typeof value!=='number' || !Number.isSafeInteger(value))) return {pages:[]};
    const from = Number(source), next = Number(target), start = Number(first), stop = Number(last);
    const limit = axis==='row' ? sheetLimits.rows : sheetLimits.columns;
    const otherLimit = axis==='row' ? sheetLimits.columns : sheetLimits.rows;
    if (from<1 || next<1 || from>=limit || next>=limit || start<1 || stop<start || stop>otherLimit) return {pages:[]};
    const key = axis==='row' ? 'rowBreaks' : 'columnBreaks';
    const breaks = settings[key]?.breaks ?? [];
    if (!breaks.some(item=>item.manual && item.position===from) || next!==from && breaks.some(item=>item.position===next)) return {pages:[]};
    const adjusted = breaks.map(item=>item.position===from && item.manual ? {...item,position:next} : item);
    const layout = createSheetPrintLayout({...printSource,printSettings:{...settings,[key]:{...settings[key],breaks:adjusted}}});
    return {pages:layout.pageRegions(axis==='row' ? {top:next,bottom:next+1,left:start,right:stop}
      : {top:start,bottom:stop,left:next,right:next+1})};
  }
  let printLayout: ReturnType<typeof createSheetPrintLayout> | undefined;
  const columns = axes.columns;
  return { outline: { ...outline, printArea: area, printTitles: titles, printBottomTitles:bottomTitles, fitToPage: printSource.fitToPage, autoPageBreaks: printSource.autoPageBreaks },
    rows, byIndex, ranges, axes, columns, printBreakPreview,
    print: (selection?: string, image = false) => selection ? print(selection, image) : (printLayout ??= print()) };
}

const formulaProjections = new WeakMap<WorkbookAst,{
  key:string; rtd?: XlsxFormulaEnvironment['rtd']; projection?:FormulaProjection
}>();

function workbookFormulaProjection(ast: WorkbookAst, formulaEnvironment?: XlsxFormulaEnvironment): FormulaProjection|undefined {
  const key = formulaContextKey(formulaEnvironment);
  const rtd = formulaEnvironment?.rtd;
  const cached = formulaProjections.get(ast);
  if (cached && cached.key === key && cached.rtd === rtd) return cached.projection;
  const offline = new Map<string,FormulaCacheState>();
  const shared = new Map<string,string>();
  let hasFormulas=false;
  for (const [sheetId,worksheet] of ast.worksheets) {
    if('pages' in worksheet) continue;
    for (const cell of worksheet.cells) {
      if (!cell.formula || formulaRestricted(worksheet,cell.reference)) continue;
      const lexical = formulaText(cell) ?? '';
      if (lexical && cell.formula.role==='follower') shared.set(sheetId+'!'+cell.reference,lexical);
      const sources = offlineFormulaSources(lexical);
      if (sources.length) {
        const state = cell.content && cell.content.kind!=='blank' ? 'cached':'pending';
        offline.set(sheetId+'!'+cell.reference,{state,sources});
      }
      hasFormulas=true;
    }
  }
  if (!hasFormulas) {
    formulaProjections.set(ast,{key,rtd});
    return;
  }
  const result = formulaSnapshot(ast,formulaEnvironment);
  const issues = new Map<string,FormulaIssue>();
  for (const key of result.unavailable) {
    const [id,address]=String(key).split('!');
    if(formulaRestricted(ast.worksheets.get(id!),address!))continue;
    const issue = formulaIssue(result,String(key),ast.worksheets);
    if (issue) issues.set(String(key),issue);
  }
  const diagnostics = result.diagnostics as readonly {kind:string;sheetId:string;cell:string}[];
  for(const item of diagnostics){
    if(!['iteration-limit','circular-reference'].includes(item.kind)||typeof item.cell!=='string')continue;
    const split=item.cell.lastIndexOf('!');
    const sheet=ast.worksheets.get(item.cell.slice(0,split));
    if(!sheet)continue;
    const limit=item.kind==='iteration-limit';
    const count=(item as {iterations?:number}).iterations;
    issues.set(item.cell,{state:'cached',code:limit?'ITERATION_LIMIT':'CIRCULAR',source:sheet.name+item.cell.slice(split),
      name:limit?'迭代未收敛'+(count===undefined?'':' ('+count+')'):'循环引用'});
  }
  const blocked = new Set(diagnostics.filter(item=>item.kind==='blocked').map(item=>item.sheetId+'!'+item.cell));
  for (const key of offline.keys()) if (!blocked.has(key)) offline.delete(key);
  const projection = {hyperlinks:result.hyperlinkTargets as Map<string,string>,shared,offline,issues};
  formulaProjections.set(ast,{key,rtd,projection});
  return projection;
}

export function readWorkbookView(ast: WorkbookAst, request: DocumentFields, metrics?: unknown,
  formulaEnvironment?: XlsxFormulaEnvironment, display?: WorkbookDisplayWindow, revision:readonly number[]=[]): unknown {
  if (request.view === 'auto-sum-plan' || request.view === 'formula-preview') {
    const sheet=String(request.sheet);
    const model=ast.worksheets.get(sheet);
    if (!model || model.opaqueSource) throw new Error('找不到可编辑的工作表');
    if (request.view==='auto-sum-plan') return {plan:planAutoSum(model,Array.isArray(request.ranges) ? request.ranges : String(request.range),true)};
    const cell=String(request.cell);
    if (!sheetAddress(cell) || typeof request.formula!=='string' || request.formula.length>8193 ||
        !Array.isArray(request.args) || request.args.length>255 || request.args.some(arg=>typeof arg!=='string'||arg.length>8192)) {
      throw new Error('请检查参数与引用位置');
    }
    return previewFormula(formulaSnapshot(ast,formulaEnvironment),sheet,cell,request.formula,request.args);
  }
  if (request.view === 'selection-spelling') return readXlsxSpelling(ast,request);
  if (request.view === 'formula-group') return readXlsxFormulaGroup(ast,request);
  if (request.view === 'solver') return readXlsxSolver(ast, request, formulaEnvironment);
  if (request.view === 'what-if') return readXlsxWhatIf(ast, request, formulaEnvironment!);
  if (request.view === 'formula-steps') {
    if (typeof request.sheet !== 'string' || typeof request.cell !== 'string') throw new Error('请选择公式单元格');
    const address = sheetAddress(request.cell);
    if (!address) throw new Error('请选择公式单元格');
    const reference = sheetColumn(address.column) + address.row;
    const cell = ast.worksheets.get(request.sheet)?.cells.find(item=>item.reference===reference);
    const expression = cell?.formula && !formulaRestricted(ast.worksheets.get(request.sheet),reference) && formulaText(cell);
    if (!expression) throw new Error('所选单元格没有可计算的公式');
    const formulaTrace: NonNullable<import('../spreadsheet/calculationTypes.js').CalculationOptions['formulaTrace']> =
      {sheetId:request.sheet,reference,steps:[],limit:false};
    calculateXlsxModel(ast.workbook,ast.worksheets,ast.sharedStrings ?? [],{
      references:[[request.sheet,reference]],skipDataTables:true,preserveUnavailable:false,formulaEnvironment,formulaTrace,
    });
    return {reference,expression,steps:formulaTrace.steps,limited:formulaTrace.limit};
  }
  if (request.view === 'formulaAudit') {
    const audit = readXlsxFormulaAudit(ast,request,formulaEnvironment!);
    const projection=workbookFormulaProjection(ast,formulaEnvironment);
    if (request.direction==='errors' && projection?.issues.size) {
      // A cached error is also an uncalculated value. Keep one entry with both facts.
      const targets=[...audit.targets].map(target=>{
        const issue=projection.issues.get(target.sheetId+'!'+target.start);
        return issue ? {...target,calculationIssue:issue,error:[target.error,issue.name,issue.source].join(' · ')} : target;
      });
      const seen=new Set(targets.map(t=>t.sheetId+'!'+t.start));
      for (const [id,issue] of projection.issues) {
        if (seen.has(id)) continue;
        const [sheetId,ref]=id.split('!');
        const owner=ast.workbook.sheets.find(s=>s.id===sheetId);
        if (!owner) continue;
        targets.push({sheetId,name:owner.name,start:ref,end:ref,visible:!owner.state||owner.state==='visible',
          error:issue.name+' · '+issue.source,calculationIssue:issue});
      }
      return {...audit,targets};
    }
    if (request.direction!=='precedents') return audit;
    const key = String(request.sheet)+'!'+String(request.cell).replaceAll('$','').toUpperCase();
    const offlineFormula = projection?.offline.get(key);
    const calculationIssue = projection?.issues.get(key);
    return {...audit,...(offlineFormula?{offlineFormula}:{}),...(calculationIssue?{calculationIssue}:{})};
  }
  if (request.view === 'spillBlockers') {
    const sheet = typeof request.sheet === 'string' ? request.sheet : '';
    const anchor = typeof request.anchor === 'string' ? sheetAddress(request.anchor) : undefined;
    if (!anchor || !ast.worksheets.has(sheet)) return { cells: [] };
    const ref = sheetColumn(anchor.column) + anchor.row;
    const result = calculateXlsxModel(ast.workbook, ast.worksheets, ast.sharedStrings!,
      { references: [[sheet, ref]], skipDataTables: true, preserveUnavailable: true, formulaEnvironment });
    const key=sheet+'!'+ref;
    const spill=result.spillSources.get(key);
    return { cells:result.spillBlockers.get(key)??[],...(spill?.blocker?{blocker:spill.blocker}:{}) };
  }
  if (request.view === 'pivotDetails') return readXlsxPivotMetadata(ast.workbook.advancedData, ast.workbook.sheets, request, ast.preview.title);
  if (request.view === 'revisionHistory') {
    return readXlsxRevisionHistory(ast.workbook.revisionHistory, ast.workbook.sheets, ast.sharedStrings, request);
  }
  if (request.view === 'number-format') return readXlsxNumberFormatPreview(ast, request);
  if (request.view === 'selection-fill') return planXlsxAstFill(ast,request);
  if (request.view === 'selection-edit' && request.operation === 'freeze-formulas')
    return planXlsxFormulaFreeze(ast,request,formulaEnvironment);
  let views = cached.get(ast);
  if (!views) {
    const formula = workbookFormulaProjection(ast, formulaEnvironment);
    cached.set(ast, views = new Map(ast.workbook.sheets.map(sheet => [sheet.id,
      sheetView(ast, sheet, metrics, formula, formulaEnvironment?.documentPath)])));
  }
  if (request.view === 'workbench') {
    const sheets = ast.workbook.sheets;
    const definedNames = (ast.workbook.definedNames ?? [])
      .filter(name => !name.hidden && name.type === 'name' && !name.name.toLowerCase().startsWith('_xlnm.')).map(name => {
      const identity = { name: name.name, scope: name.scope.sheetId };
      const range = addressRange(sheets, sheets.find(sheet => sheet.id === name.scope.sheetId), name.formula);
      if (!range || !visible(range.fromSheet)) return identity;
      const ref = (cell: typeof range.start) => sheetColumn(cell.column) + cell.row;
      return { ...identity, sheet: range.fromSheet.id, start: ref(range.start), end: ref(range.last) };
      });
    const definedNameEntries = (ast.workbook.definedNames ?? []).filter(name=>name.type==='name' && !name.name.toLowerCase().startsWith('_xlnm.'))
      .map(name=>{
        const target=addressRange(sheets,sheets.find(sheet=>sheet.id===name.scope.sheetId),name.formula);
        const model=target && ast.worksheets.get(target.fromSheet.id);
        const cell=model && !model.opaqueSource && target && cellAt(model.cells,target.start);
        const value=cell ? xlsxNumberFormatSource(cell as Parameters<typeof xlsxNumberFormatSource>[0],ast.sharedStrings??[]) : undefined;
        const literal=/^[-+]?(?:[0-9]+\.?[0-9]*|\.[0-9]+)|^"(?:[^"]|"")*"$/u.test(name.formula);
        return {name:name.name,formula:name.formula,scopeSheetId:name.scope.sheetId,comment:name.comment,
          value:value??(literal?name.formula:''),multiple:target && (target.start.row!==target.last.row||target.start.column!==target.last.column)};
      });
    const theme = ast.textResources?.theme;
    const issues=workbookFormulaProjection(ast,formulaEnvironment)?.issues;
    const calculation = issues?.size ? { ...ast.workbook.calculation,
      storedCalculationCompleted:(ast.workbook.calculation as DocumentFields)?.calculationCompleted,
      calculationCompleted:false, unavailableCount:issues.size } : ast.workbook.calculation;
    return { workbook: { sheets: [...views.values()].map(view => view.outline),
      sources:{links:ast.workbook.externalReferences?.length??0,connections:ast.workbook.connections?.length??0,
        queries:ast.workbook.advancedData?.queryTables?.length??0}, definedNames, definedNameEntries, calculation,
      dateSystem: ast.workbook.properties.dateSystem,
      identity: ast.workbook.identity, revisionHistory: xlsxRevisionSummary(ast.workbook.revisionHistory), views: ast.workbook.views, documentProperties: ast.workbook.documentProperties,
      protection: ast.workbook.security?.protection,
      customWorkbookViews: ast.workbook.customWorkbookViews, namedStyles: availableXlsxCellStyles(ast.textResources?.styles!,theme!)
        .map(({preview,...style})=>({...style,preview:previewCellStyle(preview,undefined)})),
      theme: { name: theme?.colorSchemeName,fonts:theme?.fonts,fontScheme:theme?.fontSchemeName,effect:theme?.formatScheme.name, colors: theme && Object.fromEntries(Object.entries(theme.colors)
        .map(([role, color]) => [role, '#' + color.rgb.slice(-6)])), palette:xlsxThemePalette(theme!) } } };
  }
  if (request.view === 'camera') {
    const destination = ast.workbook.sheets.find(sheet => sheet.id===request.sheet);
    if (!destination) throw new Error('The destination worksheet is unavailable');
    let source = request.source;
    if (request.drawingId !== undefined) {
      const drawing = ast.worksheets.get(destination.id)?.drawings?.find(item=>item.id===request.drawingId);
      if (!drawing?.camera) throw new Error('The linked picture is unavailable');
      source = drawing.camera.source;
    }
    const capture = cameraSourceRange(ast.workbook.sheets,destination,source);
    const view = views.get(capture.sheet.id)!;
    const printView = readWorkbookView(ast,{view:'print',sheet:capture.sheet.id,page:1,range:capture.coordinates,image:true},metrics,formulaEnvironment) as Record<string,unknown>;
    const width = Number(printView.width), height = Number(printView.height);
    if (width>4096 || height>4096) throw new RangeError('The camera rectangle exceeds 4,096 pixels');
    const point = (value: unknown) => {
      const raw = value as {row?:number;column?:number;rowOffset?:number;columnOffset?:number} | undefined;
      return {x:view.axes.columns.offset(raw?.column ?? 1)+(raw?.columnOffset ?? 0),
        y:view.axes.rows.offset(raw?.row ?? 1)+(raw?.rowOffset ?? 0)};
    };
    const origin = point(capture.range.start);
    const cameraDrawings = view.outline.drawings.flatMap(drawing => {
      if (drawing.id===request.drawingId || drawing.control || drawing.emptyGeometry) return [];
      const anchor = drawing.anchor as {kind:string; x?:number; y?:number; from?:unknown;to?:unknown;width?:number;height?:number};
      const start = anchor.kind==='absolute' ? {x:anchor.x ?? 0,y:anchor.y ?? 0} : point(anchor.from);
      const end = point(anchor.to);
      const position = {x:start.x-origin.x,y:start.y-origin.y,width:anchor.kind==='twoCell' ? end.x-start.x : anchor.width ?? 0,
        height:anchor.kind==='twoCell' ? end.y-start.y : anchor.height ?? 0};
      if (position.width<=0 || position.height<=0 || position.x>=width || position.y>=height
          || position.x+position.width<=0 || position.y+position.height<=0) return [];
      return [{...position,drawing}];
    });
    return {...printView,source:capture.source,cameraDrawings};
  }
  if (request.view === 'search') return searchXlsxWorkbook(views, ast.worksheets, ast.sharedStrings ?? [], request);
  const view = typeof request.sheet === 'string' ? views.get(request.sheet) : undefined;
  if (!view) throw new Error('找不到工作表');
  if (request.view==='conditional-scale') {
    const bounds=typeof request.range==='string' && sheetRange(request.range);
    if (!bounds) throw new RangeError('Invalid conditional format range');
    const {start,end}=bounds;
    let low=Infinity,high=-Infinity;
    for (let i=firstRowAt(view.rows,start.row);i<view.rows.length && view.rows[i]!.index<=end.row;i++) {
      for(const cell of view.rows[i]!.cells) {
        if (cell.column<start.column || cell.column>end.column || cell.textKind!=='number'&&cell.textKind!=='date') continue;
        const value=Number(cell.rawValue);
        if (!Number.isFinite(value)) continue;
        low=Math.min(low,value);
        high=Math.max(high,value);
      }
    }
    return low<=high?{low,high}:{};
  }
  if (request.view==='table-style-preview') {
    const table=ast.worksheets.get(view.outline.id)?.tables?.find(entry=>entry.id===request.tableId);
    if (!table || !ast.textResources || typeof request.style!=='string') throw new Error('请选择有效的表格和样式');
    return tableStyleSample(table,request.style,view.byIndex,ast.textResources);
  }
  if (request.view==='drawing-hit') {
    const viewport=request.viewport as Parameters<typeof sheetDrawingHit>[3];
    const point=request.point as Parameters<typeof sheetDrawingHit>[4];
    if (!viewport?.frozen || !point) throw new RangeError('Missing drawing viewport');
    const drawings=view.outline.drawings;
    for(let i=drawings.length-1;i>=0;i--) {
      const drawing=drawings[i]!;
      if (!drawing.anchor || drawing.hidden || drawing.emptyGeometry) continue;
      const tree=drawing.tree as {transform?:{rotation?:number}}|undefined;
      const hit=sheetDrawingHit(view.axes,drawing.anchor as Parameters<typeof sheetDrawingHit>[1],
        Number(drawing.rotation??tree?.transform?.rotation??0),viewport,point);
      if(hit) return {hit:{...hit,id:drawing.id,kind:drawing.kind,index:i,resourceDiagnostic:drawing.resourceDiagnostic}};
    }
    return {hit:null};
  }
  if (request.view==='print-break-preview') return view.printBreakPreview(request);
  if (request.view==='print-band-preview') {
    const {variant,header,footer}=request;
    if ((variant!=='first' && variant!=='odd' && variant!=='even') || typeof header!=='string' ||
        typeof footer!=='string' || header.length>8192 || footer.length>8192) throw new RangeError('Invalid page heading');
    const {printSettings,name}=view.outline;
    const setup=printSettings?.pageSetup;
    const images=printSettings?.paperImages??[];
    const count=view.print().count;
    const first=setup?.useFirstPageNumber ? setup.firstPageNumber??1 : 1;
    const number=first+(variant==='even'?1:variant==='odd'&&request.differentFirst===true?2:0);
    const sections=(raw:string,kind:'header'|'footer')=>headerSections(
      parseXlsxHeaderFooterContent(raw),number,count,name,images,kind,variant);
    return {number,count,header:sections(header,'header'),footer:sections(footer,'footer')};
  }
  if (request.view === 'filter-values') return xlsxFilterChoices(ast.worksheets.get(String(request.sheet)) as NonNullable<ReturnType<typeof ast.worksheets.get>> & Parameters<typeof xlsxFilterChoices>[0],request.columnId as number,
    ast.sharedStrings ?? [],ast.conditionalStyles,(row, column) => {
      const cell = view.byIndex.get(row)?.cells.find(cell=>cell.column===column);
      const format = cell?.style?.numberFormat;
      return cell && {value:String(cell.value ?? ''),style:{numberFormat:typeof format === 'string' ? format : undefined}};
    },
    ast.workbook.properties.dateSystem, request.tableId as string,ast as typeof ast & Parameters<typeof xlsxFilterChoices>[7]);
  if (request.view === 'selection-summary') {
    const manual=manualCalculationPending(ast,ast.workbook.calculation,view.outline.id);
    const model = ast.worksheets.get(view.outline.id);
    if(request.windowed===true) {
      const ranges=selectionRanges(request.ranges);
      const start=Math.min(...ranges.map(r=>r.start.row));
      const last=Math.max(...ranges.map(r=>r.end.row));
      const from=Number(request.nextRow??start);
      if (!Number.isInteger(from) || from<start || from>last) throw new RangeError('Invalid selection cursor');
      let index=firstRowAt(view.rows,from),scanned=0,nextRow:number|undefined;
      const window:Row[]=[];
      while(index<view.rows.length) {
        const row=view.rows[index++]!;
        if(row.index>last) break;
        if(window.length>=Number(request.windowRows??2048) || scanned+row.cells.length>16384) { nextRow=row.index; break; }
        scanned+=row.cells.length;
        window.push(row);
      }
      const totals=summarizeXlsxSelection(window,request,manual,request.visibleOnly===true?view.axes:undefined);
      const resources=ast.textResources;
      const formats=request.formats===true && model && resources && from===start;
      const plain=model && 'pages' in model && model.pages instanceof XlsxRowPages;
      const small=model && model.rows.length<=16384 && model.cells.length<=16384;
      const styles=!formats?{}:plain?{mixedStyles:[]}:small?
        {mixedStyles:summarizeXlsxSelectionStyles(model,request,resources.styles,resources.theme!,sheetNumberFormatRanges(ast,view.outline.id))}
        :{styleStatus:'deferred'};
      return {...totals,...styles,scanned,nextRow};
    }
    const summary = summarizeXlsxSelection(view.rows,request,manual,request.visibleOnly===true?view.axes:undefined);
    const resources = ast.textResources;
    return request.formats===true && model && resources
      ? {...summary,mixedStyles:summarizeXlsxSelectionStyles(model,request,resources.styles,resources.theme!,
        sheetNumberFormatRanges(ast,view.outline.id))} : summary;
  }
  if (request.view === 'selection-locate') return locateXlsxSelection(view.rows,view.axes,request);
  if (request.view === 'selection-painter') return xlsxPainterTargets(view.rows,request);
  if (request.view === 'selection-edge') return xlsxSelectionDataEdge(view.rows, view.axes, request);
  if (request.view === 'selection-transfer') return xlsxSelectionTransferConflicts(view.rows, request);
  if (request.view === 'selection-merge') {
    const model = ast.worksheets.get(view.outline.id);
    if (!model || model.opaqueSource) throw new Error('XLSX worksheet is unavailable');
    if (view.outline.protection?.sheet === true) throw new Error('工作表受保护，无法合并单元格。');
    const {range,destructive:covered}=describeXlsxMergeRange(model,request.range as string);
    if(request.variant==='join'||request.variant==='equal'){
      const vertical=range.start.row!==range.end.row;
      const cells=model.cells.filter(cell=>cell.row>=range.start.row&&cell.row<=range.end.row&&
        cell.column>=range.start.column&&cell.column<=range.end.column&&
        (cell.content!==undefined||cell.formula!==undefined||('metadata' in cell&&!!(cell.metadata as DocumentFields|undefined)?.richValue)));
      const source=cells.map(cell=>{
        const preview=view.byIndex.get(cell.row)?.cells.find(c=>c.column===cell.column);
        if(!preview)throw new Error('不能读取选区内的源单元格。');
        const value=String(preview.value??'');
        const key=JSON.stringify([typeof preview.rawValue,preview.rawValue??value,preview.formula??null]);
        return {ref:cell.reference,row:cell.row,column:cell.column,key,value};
      }).sort((a,b)=>a.row-b.row||a.column-b.column);
      if(request.variant==='join'){
        const joined=source.map(c=>c.value).filter(Boolean).join(request.layout==='lines'?'\n':'');
        if(joined.length>32767)throw new Error('合并后的文字超过单元格长度限制。');
        return {range:range.reference,anchor:range.startCell,joined,count:source.length};
      }
      const spans:string[]=[];
      if(vertical)source.sort((a,b)=>a.column-b.column||a.row-b.row);
      for(let i=0;i<source.length;i++){
        const first=source[i]!;
        if(!first.value)continue;
        let last=first;
        while(i+1<source.length){
          const next=source[i+1]!;
          if(next.key!==first.key || (vertical?next.column!==last.column||next.row!==last.row+1:
            next.row!==last.row||next.column!==last.column+1))break;
          last=next;i++;
        }
        if(last!==first)spans.push(first.ref+':'+last.ref);
      }
      if(request.checkBelow===true&&vertical&&range.start.column===range.end.column&&spans.length){
        const last=source.at(-1)!;
        const finalSpan=spans.at(-1)!;
        if(last.row===range.end.row&&finalSpan.endsWith(':'+last.ref)){
          let end=last.row;
          while(end<1048576){
            const neighbor=view.byIndex.get(end+1)?.cells.find(c=>c.column===last.column);
            if(!neighbor||!neighbor.value)break;
            const key=JSON.stringify([typeof neighbor.rawValue,neighbor.rawValue??String(neighbor.value),neighbor.formula??null]);
            if(key!==last.key)break;
            end++;
          }
          if(end!==last.row){
            const extended=finalSpan.split(':')[0]+':'+last.ref.replace(/[0-9]+$/u,String(end));
            try{
              describeXlsxMergeRange(model,extended);
              return {range:range.reference,spans,extended};
            }catch{ /* Do not suggest extending into a protected structure. */ }
          }
        }
      }
      return {range:range.reference,spans};
    }
    if(request.variant==='rows' && (range.end.row-range.start.row>=1000 || range.start.column===range.end.column))
      throw new Error('逐行合并请选择至少两列，一次最多 1000 行。');
    const destructive=request.variant==='rows'?covered.filter((cell:{column:number})=>cell.column!==range.start.column):covered;
    const hidden = sheetHiddenDimensions(view.outline.layout,range.start,range.end);
    return { range:range.reference, anchor:range.startCell, count:destructive.length, hiddenRows:hidden.rows, hiddenColumns:hidden.columns,
      contents:(destructive as {reference:string; row:number}[]).slice(0,6).map(cell => {
        const preview = view.byIndex.get(cell.row)?.cells.find(value => value.ref === cell.reference);
        return { cell:cell.reference, value:String((preview?.formula ? preview.formulaBarValue ?? '='+preview.formula : preview?.value) ?? '').slice(0,48) };
      }) };
  }
  if (request.view === 'selection-sort' || request.view === 'selection-region') {
    const model = ast.worksheets.get(view.outline.id);
    if (request.view==='selection-region' && request.columnEntries===true) return xlsxColumnEntries(view.rows,request,view.outline.tables);
    const authored: unknown[] = [...view.outline.tables.map(table => (table as { range?: string }).range), model?.autoFilter?.reference];
    if (request.view === 'selection-sort') {
      if(model && request.palette===true && typeof request.range==='string')
        return xlsxSortPalette(model,ast,request.range,request.column as number,request.hasHeader===true);
      if(!request.sortDialog)authored.push(model?.sortState?.reference);
    }
    // A partial selection inside a structured table sorts all its records.
    // A selection crossing its edge must not be expanded as ordinary data.
    const ribbonSort=request.view==='selection-sort' && request.sortDialog===true;
    const selected=ribbonSort ? selectionRanges(request.ranges) : [];
    let tableRange:string|undefined;
    if(selected.length===1) {
      const {start,end}=selected[0]!;
      for(const entry of view.outline.tables) {
        const reference=(entry as {range?:string}).range;
        const bounds=reference&&sheetRange(reference);
        if(!bounds||start.row>bounds.end.row||end.row<bounds.start.row||
          start.column>bounds.end.column||end.column<bounds.start.column)continue;
        if(tableRange||start.row<bounds.start.row||end.row>bounds.end.row||
          start.column<bounds.start.column||end.column>bounds.end.column)return {blocked:'table-boundary'};
        tableRange=reference;
      }
    }
    const proposal=tableRange?{range:tableRange,expanded:undefined}:suggestXlsxSelectionRange(view.rows,request,authored);
    if(request.view!=='selection-sort')return proposal;
    const area=sheetRange(proposal.expanded || proposal.range || '');
    const headers=area && view.byIndex.get(area.start.row);
    const firstValues=area&&headers?headers.cells.filter(c=>c.column>=area.start.column&&c.column<=area.end.column&&c.occupied):[];
    const hasHeader=authored.includes(proposal.expanded||proposal.range)||firstValues.length>0&&
      (!request.sortDialog||!!area&&firstValues.length===area.end.column-area.start.column+1)&&firstValues.every(c=>
      !c.formula&&c.textKind!=='number'&&c.textKind!=='date'&&c.textKind!=='boolean');
    const owner=tableRange ? model?.tables?.find(table=>(table as DocumentFields).range===tableRange) as DocumentFields|undefined : undefined;
    const state=request.sortDialog ? (owner
      ? owner.sortState??(owner.filter as DocumentFields|undefined)?.sortState
      : model?.sortState??model?.autoFilter?.sortState) as DocumentFields|undefined : undefined;
    const saved=state&&Array.isArray(state.conditions)?{
      ...state,conditions:state.conditions.map((key:DocumentFields)=>{
        const fill=key.sortBy==='cellColor';
        const rgb=(fill||key.sortBy==='fontColor')&&typeof key.differentialFormatId==='number'
          && xlsxFilterRgb(ast.conditionalStyles[key.differentialFormatId]!,fill);
        return rgb ? {...key,color:'#'+rgb} : key;
      }),
    }:undefined;
    return {...proposal,...(saved&&{saved}),hasHeader:owner?owner.headerRowCount!==0:hasHeader,headerRange:proposal.expanded || proposal.range,headers:area && headers ?
      Array.from({length:area.end.column-area.start.column+1},(_,index)=>({
        value:String(headers.cells.find(cell=>cell.column===area.start.column+index)?.value??''),
      })):[]};
  }
  if (request.view==='selection-compare'||request.view==='selection-append') {
    if(request.view==='selection-append'&&ast.workbook.security?.protection.lockStructure)throw new Error('工作簿结构保护阻止追加新工作表。');
    return planWorksheetRecords(ast.workbook.sheets,views,request);
  }
  if (request.view === 'selection-split') {
    if (view.outline.kind !== 'worksheet' || ast.workbook.security?.protection.lockStructure === true) {
      throw new Error('当前工作簿结构不允许分拆工作表。');
    }
    return planXlsxWorksheetSplit(ast.workbook.sheets,view.outline,view.byIndex,request,
      range=>readForeignClipboardSource(ast as unknown as Parameters<typeof readForeignClipboardSource>[0],
        {sheet:view.outline.id,range},formulaEnvironment));
  }
  if (request.view === 'selection-edit') return planXlsxSelectionEdit(view.byIndex,request);
  if (request.view === 'selection-copy') return copyXlsxSelection(view.byIndex, view.axes, request);
  if (request.view === 'print') {
    const selection = typeof request.range === 'string' ? request.range : undefined;
    if (selection && !sheetRange(selection)) throw new RangeError('Invalid XLSX print selection');
    const layout = view.print(selection, request.image === true);
    const located = typeof request.reference === 'string' ? layout.pageContaining(request.reference) : undefined;
    const page = layout.page(located ?? Number(request.page ?? 1));
    const errors = request.image === true ? undefined : view.outline.printSettings?.pageSetup?.errors;
    const printValue = (cell:Cell) => {
      if (!errors || errors === 'displayed' || cell.textKind !== 'error') return cell;
      return {...cell, value:errors === 'blank' ? '' : errors === 'dash' ? '--' : '#N/A', richText:undefined};
    };
    const cells = page.rows.map(row => ({ index: row.index,
      cells: (view.byIndex.get(row.index)?.cells ?? []).filter(cell => page.columnSet.has(cell.column)).map(printValue) }));
    const rowSet = new Set(page.rows.map(row => row.index));
    const merges = view.outline.merges.filter(merge =>
      page.rows.some(row => row.index >= merge.startRow && row.index <= merge.endRow)
      && page.columns.some(column => column.index >= merge.startColumn && column.index <= merge.endColumn));
    const mergeAnchors = merges.flatMap(merge => rowSet.has(merge.startRow) && page.columnSet.has(merge.startColumn)
      ? [] : anchorOf(view.byIndex, merge).map(printValue));
    const { columnSet, ...surface } = page;
    const objects=request.image===true || 'endNotes' in page ? [] : pageObjects(page,view.axes,view.outline.drawings);
    return { ...surface, cells, merges, mergeAnchors, ...(objects.length && {objects}), count: layout.count };
  }
  if (request.view !== 'grid') throw new TypeError('Unknown XLSX view');
  function coordinate(field: string, maximum: number): number {
    const value = request[field];
    if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 1 || value > maximum)
      throw new RangeError('无效的工作表窗口参数 ' + field);
    return value;
  }
  const rowStart = coordinate('rowStart', sheetLimits.rows);
  const columnStart = coordinate('columnStart', sheetLimits.columns);
  const rowEnd = Math.min(sheetLimits.rows, rowStart + coordinate('rowCount', sheetLimits.rows) - 1);
  const columnEnd = Math.min(sheetLimits.columns, columnStart + coordinate('columnCount', sheetLimits.columns) - 1);
  const rows: Row[] = [];
  const textNeighbors: Cell[] = [];
  let returned = 0, scanned = 0;
  for (let index = firstRowAt(view.rows,rowStart); index < view.rows.length && view.rows[index]!.index <= rowEnd; index++) {
    const row = view.rows[index]!;
    scanned+=row.cells.length;
    if(scanned>1048576) throw Object.assign(new RangeError('工作表窗口扫描量超过上限，请缩小窗口'),{code:'XLSX_GRID_SCAN_LIMIT'});
    const cells = row.cells.filter(cell => cell.column >= columnStart && cell.column <= columnEnd);
    returned += cells.length;
    if (returned > 100_000) throw new RangeError('工作表窗口超过单次读取上限');
    if (cells.length) rows.push({ index: row.index, cells });
    if (request.includeTextNeighbors === true) {
      const visible = (cell: Cell) => cell.occupied && view.columns.size(cell.column) > 0;
      const prior = row.cells.findLast(cell => cell.column < columnStart && visible(cell));
      const following = row.cells.find(cell => cell.column > columnEnd && visible(cell));
      if (prior) textNeighbors.push(prior);
      if (following) textNeighbors.push(following);
      returned += Number(!!prior) + Number(!!following);
      if (returned > 100_000) throw new RangeError('工作表窗口超过单次读取上限');
    }
  }
  const mergeAnchors = view.outline.merges.flatMap(merge => {
    if (!intersectsSheetMerge(merge, rowStart, columnStart, rowEnd, columnEnd)
        || merge.startRow >= rowStart && merge.startColumn >= columnStart) return [];
    return anchorOf(view.byIndex, merge);
  });
  const peerId = request.compareSheet;
  const peer = typeof peerId === 'string' && peerId !== request.sheet ? views.get(peerId) : undefined;
  const differences = peer?.outline.kind === 'worksheet' && view.outline.kind === 'worksheet'
    ? compareGridRows(rows,peer.rows,rowStart,rowEnd,columnStart,columnEnd) : [];
  const pagination = request.includePageBreaks===true ? view.print() : undefined;
  const pageWindow = {top:rowStart,bottom:rowEnd,left:columnStart,right:columnEnd};
  const window=request.view==='grid' && display?.project(request.target,revision,view.axes,view.outline.view,pageWindow,ast.workbook.calculation);
  return { ...(window && {window}), ...(request.measured===true && {scanned,returned}), rows: appendBlankFormats(rows, view.ranges, rowStart, rowEnd, columnStart, columnEnd, returned + mergeAnchors.length),
    ...(differences.length ? { differences } : {}),
    ...(mergeAnchors.length ? { mergeAnchors } : {}), ...(textNeighbors.length ? { textNeighbors } : {}),
    ...(pagination ? {pageBreaks:pagination.boundaries(pageWindow),printPages:pagination.pageRegions(pageWindow)} : {}),
  };
}


function firstRowAt(rows: readonly Row[], start: number): number {
  let first = 0;
  let last = rows.length;
  while (first < last) {
    const middle = (first + last) >>> 1;
    if (rows[middle]!.index < start) first = middle + 1;
    else last = middle;
  }
  return first;
}

function compareGridRows(rows: readonly Row[], peer: readonly Row[],
    top: number, bottom: number, left: number, right: number) {
  const present = (cell: Cell) => cell.formula !== undefined
    || (cell.rawValue ?? cell.value) !== undefined && (cell.rawValue ?? cell.value) !== '';
  const own = new Map(rows.flatMap(row => row.cells.filter(present).map(cell => [cell.ref,cell] as const)));
  const differences: {cell:string;kind:'different'|'only-here'|'only-other'}[] = [];
  const record = (cell: string, kind: typeof differences[number]['kind']) => {
    if (differences.length >= 100_000) throw new RangeError('工作表比较窗口超过单次读取上限');
    differences.push({cell,kind});
  };
  for (let index = firstRowAt(peer,top); index < peer.length && peer[index]!.index <= bottom; index++) {
    for (const cell of peer[index]!.cells) {
      if (cell.column < left || cell.column > right || !present(cell)) continue;
      const source = own.get(cell.ref);
      if (!source) record(cell.ref,'only-other');
      else if (source.formula !== cell.formula || source.textKind !== cell.textKind
          || !Object.is(source.rawValue ?? source.value,cell.rawValue ?? cell.value)) record(cell.ref,'different');
      own.delete(cell.ref);
    }
  }
  for (const cell of own.keys()) record(cell,'only-here');
  return differences;
}

function anchorOf(rows: ReadonlyMap<number, Row>, merge: SheetMerge): Cell[] {
  const cell = rows.get(merge.startRow)?.cells.find(cell => cell.column === merge.startColumn);
  return cell ? [cell] : [];
}

function appendBlankFormats(rows: Row[], ranges: NumberFormatRange[],
  rowStart: number, rowEnd: number, columnStart: number, columnEnd: number, returned: number): Row[] {
  if (!ranges.length) return rows;
  const existing = new Map(rows.map(row => [row.index, new Map(row.cells.map(cell => [cell.column, cell]))]));
  for (const { range, format } of ranges.slice().reverse()) {
    const startColumn = Math.max(columnStart, range.start.column);
    const endColumn = Math.min(columnEnd, range.end.column);
    if (startColumn > endColumn) continue;
    for (let row = Math.max(rowStart, range.start.row); row <= Math.min(rowEnd, range.end.row); row++) {
      let cells = existing.get(row);
      if (!cells) existing.set(row, cells = new Map());
      for (let column = startColumn; column <= endColumn; column++) {
        if (cells.has(column)) continue;
        if (++returned > 100_000) throw new RangeError('工作表窗口超过单次读取上限');
        cells.set(column, { row, column, ref: sheetColumn(column) + row, value: '', style: { numberFormat: format.source } });
      }
    }
  }
  return [...existing.entries()].sort(([a], [b]) => a - b).map(([index, cells]) => ({
    index, cells: [...cells.values()].sort((a, b) => a.column - b.column),
  }));
}

function visible(sheet: Sheet): boolean {
  return sheet.state !== 'hidden' && sheet.state !== 'veryHidden';
}
