import type { CalculationContext, SpreadsheetEdit, SpreadsheetSnapshot, XlsxDefinedNameEdit } from '../spreadsheet/spreadsheetTypes.js';
import type { OoxmlArchiveEntries, OoxmlDraftEntries } from '@mokrew/document/opc/ooxml/index';
import { prepareXlsxFormControl } from '../ast/formControlLinks.js';
import { planXlsxPivotRevision } from '../ast/pivotRevision.js';
import { layoutQueryOutput } from '../ast/queryOutput.js';
import { applyXlsxWhatIf } from '../ast/whatIfAnalysis.js';
import { lookupCell } from './handles.js';
import { syncDeclaredSharedStringCount } from '../spreadsheet/sharedStrings.js';
import { invalidateXlsxCalculationChain } from '../spreadsheet/calculationChain.js';
import { formatXlsxCellReference, parseXlsxCellReference } from '../spreadsheet/cellReference.js';
import { applyXlsxCommand, XLSX_COMMAND_CATALOG } from '../spreadsheet/commandProtocol.js';
import { convertXlsxConformance } from '../spreadsheet/conformanceEditor.js';
import { applyXlsxDefinedNameEdit } from '../spreadsheet/definedNameEditor.js';
import { editXlsxFormulaGroup } from '../spreadsheet/formulaGroupEditor.js';
import { editLinkedQueryRange, editLinkedWorkbook } from '../spreadsheet/linkedWorkbookEditor.js';
import { connectXlsxPivotSlicers } from '../spreadsheet/pivotSlicerEditor.js';
import { applyXlsxPivotCalculation,applyXlsxPivotOptions,applyXlsxPivotRevisionParts } from '../spreadsheet/pivotDefinitionEditor.js';
import { applyXlsxPivotFieldFilter, applyXlsxPivotSlicerFilter, insertXlsxPivotSlicer, insertTableSlicer, editSheetSlicer } from '../spreadsheet/pivotSlicerEditor.js';
import { applyXlsxPivotTimeline } from '../spreadsheet/pivotTimelineEditor.js';
import { applyXlsxPivotGroup } from '../spreadsheet/pivotGroupEditor.js';
import { nativeProtectionEdits } from '../spreadsheet/protection.js';
import { applyXlsxStructuredTableCommand } from '../spreadsheet/structuredTableCommands.js';
import { applyXlsxRangeStyleEdit } from '../spreadsheet/styleEditor.js';
import {applyOoxmlCustomPropertyCommand} from '@mokrew/document/opc/ooxml/properties';
import {readXlsxPackageGraph,xlsxPartDrafts} from '../opc/partTrees.js';
import { applyXlsxThemeColors } from '../spreadsheet/theme.js';
import { applyXlsxWorksheetPrintSettingsEdit } from '../spreadsheet/worksheetPrint.js';

const annotationEdits = new Map([
  ['sheet.setComment', 'note'], ['sheet.deleteComment', 'note'],
  ['sheet.setCommentLayout', 'noteLayout'],
  ['sheet.addThreadedComment', 'thread'], ['sheet.deleteThreadedComment', 'thread'],
  ['sheet.setThreadedCommentText','threadText'],
  ['sheet.setThreadedCommentDone', 'threadStatus'],
]);

const registeredCommands = new Map(XLSX_COMMAND_CATALOG.map(command => [command.kind, command]));
const workbookProperties = new Map([
  ['workbook.disableExternalRefresh', 'externalRefresh'],
  ['workbook.setWebPublishing', 'webPublishing'],
  ['workbook.setSmartTagRegistry', 'smartTagTypes'],
  ['workbook.compactSharedStrings', 'sharedStrings'],
  ['workbook.rebuildCalculationChain', 'calculationChain'],
  ['workbook.deleteCalculationChain', 'calculationChain'],
  ['workbook.setConnection', 'connections'],
  ['workbook.removeConnection', 'connections'],
  ['workbook.setPivotCache', 'pivotCaches'],
  ['workbook.removePivotCache', 'pivotCaches'],
  ['workbook.removeExternalReference', 'externalReferences'],
  ['workbook.upsertCustomView', 'customWorkbookViews'],
  ['workbook.deleteCustomView', 'customWorkbookViews'],
]);
const worksheetProperties = new Map([
  ['sheet.setPhoneticProperties', 'phoneticProperties'],
  ['sheet.setScenarios', 'scenarios'],
  ['sheet.setCellWatches', 'cellWatches'],
  ['sheet.setIgnoredErrors', 'ignoredErrors'],
  ['sheet.setSortState', 'sortState'],
  ['sheet.setCustomViews', 'customViews'],
  ['sheet.setCustomProperties', 'customProperties'],
  ['sheet.setSmartTags', 'smartTags'],
  ['sheet.setWebPublishItems', 'webPublishItems'],
  ['sheet.addTable', 'tables'],
  ['sheet.updateTable', 'tables'],
  ['sheet.deleteTable', 'tables'],
  ['sheet.deleteDrawing', 'drawings'],
  ['sheet.setCellProperties', 'properties'],
  ['sheet.setSharedString', 'sharedString'],
  ['sheet.setRichValue', 'richValue'],
]);

export function xlsxSourceEdit(command: SpreadsheetEdit, filePath: string, workbook: SpreadsheetSnapshot, formulaEnvironment: CalculationContext, options: Record<string, unknown> = {}) {
  if (command.kind === 'document.setConformance') return {
    nodeId: workbook.workbook.meta.nodeId,
    property: 'conformance',
    apply: (entries: Map<string, Uint8Array>) => convertXlsxConformance(entries, command.conformance, workbook),
  };
  if(command.kind==='sheet.filterPivotTimeline') return {nodeId:String(command.cachePart),property:'timelineSelection',
    apply:(entries: Map<string, Uint8Array>)=>applyXlsxPivotTimeline(entries,workbook,command)};
  if(command.kind==='sheet.setPivotConnections')return {nodeId:String(command.pivotId),property:'pivotConnections',
    apply:(entries: Map<string, Uint8Array>)=>connectXlsxPivotSlicers(entries,workbook,command)};
  if(command.kind==='sheet.setPivotCalculation')return {nodeId:String(command.pivotId),property:'pivotCalculation',
    apply:(entries: Map<string, Uint8Array>)=>applyXlsxPivotCalculation(entries,workbook,command)};
  if(command.kind==='sheet.setPivotOptions')return {nodeId:String(command.pivotId),property:'pivotOptions',
    apply:(entries: Map<string, Uint8Array>)=>applyXlsxPivotOptions(entries,workbook,command)};
  if (command.kind==='sheet.setPivotGroupCollapsed') return {
    nodeId:String(command.pivotId),property:'detailVisibility',apply:(entries: Map<string, Uint8Array>)=>applyXlsxPivotGroup(entries,workbook,command),
  };
  if(command.kind==='sheet.filterPivotSlicer') return {nodeId:String(command.cachePart),property:'slicerSelection',
    apply:(entries: Map<string, Uint8Array>)=>applyXlsxPivotSlicerFilter(entries,workbook,command)};
  if(command.kind==='sheet.filterPivotField') return {nodeId:String(command.pivotId),property:'pivotFieldFilter',
    apply:(entries: Map<string, Uint8Array>)=>applyXlsxPivotFieldFilter(entries,workbook,command)};
  if (command.kind==='sheet.insertTableSlicer') return {nodeId:String(command.tableId),property:'slicer',
    apply:(entries: Map<string, Uint8Array>)=>insertTableSlicer(entries,workbook,command)};
  if (command.kind==='sheet.editSlicer') return {nodeId:String(command.name),property:'slicer',
    apply:(entries: Map<string, Uint8Array>)=>editSheetSlicer(entries,workbook,command)};
  if(command.kind==='sheet.insertPivotSlicer') return {nodeId:String(command.pivotId),property:'slicer',
    apply:(entries: Map<string, Uint8Array>)=>insertXlsxPivotSlicer(entries,workbook,command)};
  if (command.kind==='sheet.revisePivotFields'||command.kind==='sheet.refreshPivotCache') return {
    nodeId:String(command.pivotId),property:command.kind==='sheet.refreshPivotCache'?'pivotCache':'pivotFields',
    apply:(entries: Map<string, Uint8Array>)=>{
      const revision=planXlsxPivotRevision(workbook,command);
      applyXlsxPivotRevisionParts(entries,revision);
      if(revision.queryRows)layoutQueryOutput(entries,workbook as Parameters<typeof layoutQueryOutput>[1],command.sheetId,revision.plans[0].location,true,revision.queryRows);
    },
  };
  if (command.kind==='sheet.editFormulaGroup') return {
    nodeId:`xlsx:worksheet:${command.sheetId}:formula-group:${command.master}`,property:'groupedFormula',
    apply:(entries: Map<string, Uint8Array>)=>editXlsxFormulaGroup(entries,workbook,command),
  };
  if (['sheet.saveWhatIfScenario','sheet.applyWhatIfScenario','sheet.createWhatIfTable','sheet.applyGoalSeek'].includes(command.kind!)) return {
    nodeId: `xlsx:worksheet:${command.sheetId}:what-if`,property:'whatIf',
    apply: (entries: Map<string, Uint8Array>) => applyXlsxWhatIf(entries,command,workbook,formulaEnvironment),
  };
  if (['workbook.replaceLinkedWorkbook', 'workbook.refreshLinkedWorkbook'].includes(command.kind!)) return {
    nodeId: `xlsx:external-workbook:${command.part}`, property: 'externalWorkbook',
    apply: (entries: OoxmlArchiveEntries) => editLinkedWorkbook(entries as Parameters<typeof editLinkedWorkbook>[0], workbook, command, filePath),
  };
  if (command.kind === 'sheet.setQueryTableRange') return {
    nodeId: `xlsx:worksheet:${command.sheetId}:query:${command.part}`, property: 'range',
    apply: (entries: OoxmlArchiveEntries) => editLinkedQueryRange(entries as Parameters<typeof editLinkedQueryRange>[0], workbook, command),
  };
  if (command.kind === 'sheet.sortRange') return {
    nodeId: `xlsx:worksheet:${command.sheetId}:sort`,
    property: 'sortState',
    apply: (entries: OoxmlArchiveEntries) => applyXlsxCommand(entries, command),
  };
  if (command.kind === 'sheet.manageStructuredTable') return {
    nodeId: `xlsx:worksheet:${command.sheetId}:table:${command.tableId ?? command.name}`,
    property: 'structuredTable',
    apply: (entries: Map<string, Uint8Array>) => applyXlsxStructuredTableCommand(entries, command),
  };
  if (command.kind === 'sheet.moveRange' || command.kind === 'sheet.copyRange') return {
    nodeId: `xlsx:worksheet:${command.destinationSheetId}:${command.kind === 'sheet.moveRange' ? 'cut' : 'paste'}:${command.destinationCell}`,
    property: command.kind === 'sheet.moveRange' ? 'moveRange' : 'copyRange',
    apply: (entries: OoxmlArchiveEntries) => applyXlsxCommand(entries, command),
  };
  if (['workbook.addSheet', 'workbook.copySheet', 'workbook.deleteSheet', 'sheet.setTabColor', 'sheet.setOutline'].includes(command.kind!)) return {
    nodeId: command.sheetId ? `xlsx:worksheet:${command.sheetId}` : 'xlsx:workbook',
    property: command.kind!.split('.')[1], apply: (entries: OoxmlArchiveEntries) => applyXlsxCommand(entries, command),
  };
  if (command.kind === 'workbook.renameSheet') return {
    nodeId: `xlsx:worksheet:${command.sheetId}`, property: 'name',
    apply: (entries: OoxmlArchiveEntries) => applyXlsxCommand(entries, command, { workbookName: String(filePath).split(/[\\/]/u).at(-1) }),
  };
  if (['workbook.importDelimitedSheet', 'workbook.importWorksheet', 'workbook.createChartDashboard'].includes(command.kind!)) return {
    nodeId: 'xlsx:workbook:structure', property: 'worksheets',
    apply: (entries: OoxmlArchiveEntries) => applyXlsxCommand(entries, command),
  };
  if (['sheet.insertRows', 'sheet.deleteRows', 'sheet.insertColumns', 'sheet.deleteColumns', 'sheet.moveRows', 'sheet.moveColumns'].includes(command.kind!)) return {
    nodeId: `xlsx:worksheet:${command.sheetId}:grid`, property: command.kind!.endsWith('Rows') ? 'rows' : 'columns',
    apply: (entries: OoxmlArchiveEntries) => applyXlsxCommand(entries, command),
  };
  if (command.kind === 'sheet.insertCells' || command.kind === 'sheet.deleteCells') return {
    nodeId: `xlsx:worksheet:${command.sheetId}:grid`, property: command.kind.split('.')[1],
    apply: (entries: OoxmlArchiveEntries) => applyXlsxCommand(entries,command),
  };
  if (command.kind === 'sheet.setBackgroundImage') return {
    nodeId: `xlsx:worksheet:${command.sheetId}`, property: 'backgroundImage',
    apply: (entries: OoxmlArchiveEntries) => applyXlsxCommand(entries,command),
  };
  if (annotationEdits.has(command.kind!)) return {
    nodeId: `xlsx:worksheet:${command.sheetId}:review:${command.commentId ?? command.parentId ?? command.cell}`,
    property: annotationEdits.get(command.kind!), apply: (entries: OoxmlArchiveEntries) => applyXlsxCommand(entries, command),
  };
  if (nativeProtectionEdits.has(command.kind!)) return {
    nodeId: command.kind === 'workbook.setSecurity' ? 'xlsx:workbook' : 'xlsx:worksheet:' + command.sheetId,
    property: command.kind === 'sheet.setProtectedRanges' ? 'protectedRanges' : 'protection',
    apply: (entries: OoxmlArchiveEntries) => applyXlsxCommand(entries, command),
  };
  if (command.kind === 'sheet.setRangeStyle') return {
    nodeId: `xlsx:range-format:${command.sheetId}:${command.range}`,
    property: 'style', apply: (entries: Map<string, Uint8Array>) => applyXlsxRangeStyleEdit(entries, command),
  };
  if(command.kind==='workbook.setFinal')return {
    nodeId:'xlsx:workbook:document-properties',property:'final',apply:(entries: OoxmlDraftEntries)=>{
      if(typeof command.final!=='boolean')throw new TypeError('定稿状态无效');
      // Resolve relationships from the current trees, including unsaved changes to content types.
      return applyOoxmlCustomPropertyCommand(entries,{name:'_MarkAsFinal',valueType:'bool',value:true,remove:!command.final},
        {model:readXlsxPackageGraph(entries),xmlParts:xlsxPartDrafts(entries)});
    },
  };
  if (command.kind === 'workbook.setThemeColors') return {
    nodeId: 'xlsx:workbook:theme', property: 'themeColors', apply: (entries: Map<string, Uint8Array>) => applyXlsxThemeColors(entries, command),
  };
  if (command.kind === 'sheet.setPrintSettings') return {
    nodeId: `xlsx:worksheet:${command.sheetId}:print`, property: 'printSettings',
    apply: (entries: Map<string, Uint8Array>) => applyXlsxWorksheetPrintSettingsEdit(entries, command as Parameters<typeof applyXlsxWorksheetPrintSettingsEdit>[1]),
  };
  if (command.kind === 'sheet.setCellCheckbox') return {
    nodeId: 'xlsx:cell:'+command.sheetId+':'+command.cell, property:'control',
    apply: (entries: OoxmlArchiveEntries) => applyXlsxCommand(entries, command),
  };
  if (command.kind === 'sheet.insertCellImage') return {
    nodeId: `xlsx:cell:${command.sheetId}:${command.cell}`, property: 'cellImage',
    apply: (entries: Map<string, Uint8Array>) => {
      const replaced = (lookupCell(workbook, command as Parameters<typeof lookupCell>[1])?.content as Record<string, any>)?.kind === 'sharedString';
      applyXlsxCommand(entries, command);
      if (replaced) syncDeclaredSharedStringCount(entries);
    },
  };
  if (['sheet.deleteFormControl','sheet.setFormControlLink','sheet.setFormCheckboxState','sheet.setFormControlProperties','sheet.setFormControlValue'].includes(command.kind!)) return {
    nodeId: `xlsx:worksheet:${command.sheetId}:control:${command.controlId}`,
    property: command.kind === 'sheet.setFormControlLink' ? 'linkedCell' :
      command.kind === 'sheet.setFormCheckboxState' ? 'checked' : 'control',
    form:true, apply: (entries: OoxmlArchiveEntries,stageFormCell?: (cell: any) => void) => applyXlsxCommand(entries,prepareXlsxFormControl(workbook,command),{stageFormCell}),
  };
  if (['sheet.setHyperlink','sheet.deleteHyperlink'].includes(command.kind!)) return {
    nodeId: `xlsx:worksheet:${command.sheetId}:link:${command.range}`, property:'hyperlink', apply: (entries: OoxmlArchiveEntries)=>applyXlsxCommand(entries,command),
  };
  if (['sheet.addImage','sheet.groupDrawings','sheet.addShape','sheet.addTextBox','sheet.addWordArt','sheet.addFormCheckbox','sheet.addFormControl','sheet.addCamera','sheet.addFileAttachment','sheet.copyChart'].includes(command.kind!)) return {
    nodeId: `xlsx:worksheet:${command.sheetId}`, property: 'drawings',
    apply: (entries: OoxmlArchiveEntries) => applyXlsxCommand(entries, command.kind === 'sheet.addFormControl'
      ? { ...command, columnDigitWidth: workbook.columnDigitWidth } : command),
  };
  if (['sheet.setDrawingAnchor','sheet.setDrawingCrop','sheet.replaceDrawingImage','sheet.setDrawingAlternativeText'].includes(command.kind!)) return {
    nodeId: `xlsx:${command.drawingId}`, property: command.kind === 'sheet.setDrawingAnchor' ? 'anchor'
      : command.kind === 'sheet.setDrawingCrop' ? 'crop' : command.kind === 'sheet.replaceDrawingImage' ? 'media' : 'alternativeText',
    apply: (entries: OoxmlArchiveEntries) => applyXlsxCommand(entries, command.kind === 'sheet.setDrawingAnchor'
      ? { ...command, columnDigitWidth: workbook.columnDigitWidth } : command),
  };
  if (command.kind==='sheet.setShapeText') return {nodeId:`xlsx:${command.drawingId}`,property:'text',
    apply:(entries: OoxmlArchiveEntries)=>applyXlsxCommand(entries,command)};
  if (command.kind==='sheet.setDrawingAppearance') return {nodeId:`xlsx:${command.drawingId}`,property:'appearance',
    apply:(entries: OoxmlArchiveEntries)=>applyXlsxCommand(entries,command)};
  if (command.kind==='sheet.setDrawingRotation') return {nodeId:`xlsx:${command.drawingId}`,property:'rotation',
    apply:(entries: OoxmlArchiveEntries)=>applyXlsxCommand(entries,command)};
  if (['sheet.insertSparkline','sheet.setSparklineGroup','sheet.deleteSparklineGroup','sheet.setSparklineType'].includes(command.kind!)) return {
    nodeId: `xlsx:worksheet:${command.sheetId}${command.groupId ? ':' + command.groupId : ''}`,
    property: command.kind === 'sheet.setSparklineType' ? 'sparklineType' : 'sparklines',
    apply: (entries: OoxmlArchiveEntries) => applyXlsxCommand(entries,command),
  };
  if (command.kind === 'sheet.refreshChartCaches') return {
    nodeId: `xlsx:${command.drawingId}`, property: 'chartCaches', apply: (entries: OoxmlArchiveEntries) => applyXlsxCommand(entries,command),
  };
  if (command.kind === 'sheet.refreshWorksheetCharts') return {
    nodeId: `xlsx:worksheet:${command.sheetId}`, property: 'chartCaches', apply: (entries: OoxmlArchiveEntries) => applyXlsxCommand(entries, command),
  };
  if (['sheet.addChart', 'sheet.moveChartToSheet', 'sheet.createPivotChart', 'sheet.updateChartSeries', 'sheet.setChartType', 'sheet.setChartCategoryAxis',
    'sheet.setChartTrendline', 'sheet.setChartSecondaryAxis', 'sheet.setChartAxisScale', 'sheet.setChartLegend', 'sheet.setChartTitle', 'sheet.setChartDisplay', 'sheet.setChartSource', 'sheet.setChartElements','sheet.setChartAppearance', 'sheet.setChartSelection',
    'sheet.setChartDataLabels', 'sheet.setChartErrorBars'].includes(command.kind!)) return {
    nodeId: command.drawingId ? `xlsx:${command.drawingId}` : `xlsx:worksheet:${command.sheetId}`,
    property: command.kind!.startsWith('sheet.setChart') ? command.kind!.slice('sheet.setChart'.length, 'sheet.setChart'.length + 1).toLowerCase()
      + command.kind!.slice('sheet.setChart'.length + 1) : command.drawingId ? 'series' : 'drawings',
    apply: (entries: OoxmlArchiveEntries) => applyXlsxCommand(entries, command, { workbookName: String(filePath).split(/[\\/]/u).at(-1) }),
  };
  if (command.scopeSheetId && /^_xlnm\.(?:Print_Area|Print_Titles)$/u.test(command.name ?? '')
      && ['workbook.upsertDefinedName', 'workbook.deleteDefinedName'].includes(command.kind!)) {
    const kind = command.kind === 'workbook.deleteDefinedName' ? 'deleteDefinedName' : 'upsertDefinedName';
    return {
      nodeId: `xlsx:worksheet:${command.scopeSheetId}:print:${command.name}`, property: 'definedName',
      apply: (entries: Map<string, Uint8Array>) => applyXlsxDefinedNameEdit(entries, { ...command, kind } as XlsxDefinedNameEdit),
    };
  }
  if (['workbook.upsertDefinedName','workbook.moveDefinedNameScope','workbook.renameDefinedName','workbook.deleteDefinedName'].includes(command.kind!)) {
    return {
      nodeId: `xlsx:defined-name:${command.scopeSheetId ?? 'workbook'}:${command.name}`,
      property: 'definedName',
      apply: (entries: Map<string, Uint8Array>) => {
        if (!['workbook.moveDefinedNameScope','workbook.renameDefinedName'].includes(command.kind!)) return applyXlsxCommand(entries,command);
        const parts = applyXlsxDefinedNameEdit(entries,{ ...command,kind:command.kind!.slice('workbook.'.length) } as Parameters<typeof applyXlsxDefinedNameEdit>[1]);
        if (parts.length) invalidateXlsxCalculationChain(entries);
      },
    };
  }
  const descriptor = registeredCommands.get(command.kind);
  if (!descriptor) return undefined;
  const target = descriptor.scope === 'workbook' ? workbookReceipt(workbook.workbook, command)
    : worksheetReceipt(workbook, command);
  return { ...target, apply: (entries: OoxmlArchiveEntries) => applyXlsxCommand(entries, command, options) };
}

function workbookReceipt(workbook: Record<string, any>, command: SpreadsheetEdit) {
  const property = workbookProperties.get(command.kind!) ?? command.kind!.split('.')[1];
  let target;
  if (property === 'connections') target = workbook.connections.find((item: Record<string, any>) => item.connectionId === command.connectionId);
  if (property === 'pivotCaches') target = workbook.pivotCaches.find((item: Record<string, any>) => item.cacheId === command.cacheId);
  if (property === 'externalReferences') target = workbook.externalReferences.find((item: Record<string, any>) => item.id === command.externalReferenceId);
  if (property === 'customWorkbookViews' && typeof command.guid === 'string') {
    const guid = command.guid.toUpperCase();
    target = workbook.customWorkbookViews.find((item: Record<string, any>) => item.guid?.toUpperCase() === guid);
  }
  return {
    nodeId: target?.id ? 'xlsx:' + target.id : workbook.meta.nodeId,
    property,
  };
}

function worksheetReceipt(workbook: Record<string, any>, command: SpreadsheetEdit) {
  const sheetId = command.sheetId ?? command.destinationSheetId
    ?? workbook.workbook.sheets.find((sheet: Record<string, any>) => sheet.name === command.sheet || sheet.id === command.sheet)?.id;
  if (!sheetId) throw new Error('XLSX worksheet was not found: ' + (command.sheet ?? command.kind));
  const worksheet = workbook.worksheets.get(sheetId);
  const cell = typeof command.cell === 'string' ? formatXlsxCellReference(parseXlsxCellReference(command.cell)) : undefined;
  const target = command.drawingId ?? command.tableId;
  return {
    nodeId: cell && sheetId ? 'xlsx:cell:' + sheetId + ':' + cell
      : target ? 'xlsx:' + target : worksheet?.meta.nodeId ?? 'xlsx:worksheet:' + sheetId,
    property: worksheetProperties.get(command.kind!) ?? command.kind!.split('.')[1],
  };
}
