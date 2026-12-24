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
import { optionalField } from '@mokrew/contracts/field-values';
import type { XlsxExternalReferenceModel, XlsxConnectionModel, XlsxPivotCacheModel, XlsxCustomWorkbookViewModel } from '../spreadsheet/spreadsheetTypes.js';
import type { CalculationContext, SpreadsheetSnapshot, XlsxDefinedNameEdit } from '../spreadsheet/spreadsheetTypes.js';

import { prepareXlsxFormControl } from '../ast/formControlLinks.js';
import { planXlsxPivotRevision } from '../ast/pivotRevision.js';
import { layoutQueryOutput } from '../ast/queryOutput.js';
import { applyXlsxWhatIf } from '../ast/whatIfAnalysis.js';
import { lookupCell } from './handles.js';
import { syncDeclaredSharedStringCount } from '../spreadsheet/sharedStrings.js';
import { invalidateXlsxCalculationChain } from '../spreadsheet/calculationChain.js';
import { formatXlsxCellReference, parseXlsxCellReference } from '../spreadsheet/cellReference.js';
import { applyXlsxCommand, isSourceKind, XLSX_COMMAND_CATALOG, type ControlCell, type SourceCommand, type SourceOptions } from '../spreadsheet/commandProtocol.js';
import { convertXlsxConformance } from '../spreadsheet/conformanceEditor.js';
import { applyXlsxDefinedNameEdit } from '../spreadsheet/definedNameEditor.js';
import { editXlsxFormulaGroup } from '../spreadsheet/formulaGroupEditor.js';
import { editLinkedQueryRange, editLinkedWorkbook } from '../spreadsheet/linkedWorkbookEditor.js';
import { connectXlsxPivotSlicers } from '../spreadsheet/pivotSlicerEditor.js';
import { applyXlsxPivotCalculation,applyXlsxPivotOptions,applyXlsxPivotRevisionParts } from '../spreadsheet/pivotDefinitionEditor.js';
import { applyXlsxPivotFieldFilter, applyXlsxPivotSlicerFilter, insertXlsxPivotSlicer, insertTableSlicer, editSheetSlicer } from '../spreadsheet/pivotSlicerEditor.js';
import { applyXlsxPivotTimeline } from '../spreadsheet/pivotTimelineEditor.js';
import { applyXlsxPivotGroup } from '../spreadsheet/pivotGroupEditor.js';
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

type LinkedWorkbookEdit = {part:string;path:string;base64:string;sourceSha256?:string};
type CustomEdits = {
  'document.setConformance':{conformance:'strict'|'transitional'};
  'sheet.manageStructuredTable':Parameters<typeof applyXlsxStructuredTableCommand>[1];
  'workbook.setThemeColors':Parameters<typeof applyXlsxThemeColors>[1];
  'workbook.setFinal':{final:boolean};
  'sheet.setQueryTableRange':{sheetId:string;part:string;range:string};
  'workbook.refreshLinkedWorkbook':LinkedWorkbookEdit;
  'workbook.replaceLinkedWorkbook':LinkedWorkbookEdit;
  'workbook.moveDefinedNameScope':Omit<Extract<XlsxDefinedNameEdit,{kind:'moveDefinedNameScope'}>,'kind'>;
  'workbook.renameDefinedName':Omit<Extract<XlsxDefinedNameEdit,{kind:'renameDefinedName'}>,'kind'>;
  'sheet.filterPivotTimeline':Parameters<typeof applyXlsxPivotTimeline>[2];
  'sheet.setPivotConnections':Parameters<typeof connectXlsxPivotSlicers>[2];
  'sheet.setPivotCalculation':Parameters<typeof applyXlsxPivotCalculation>[2];
  'sheet.setPivotOptions':Parameters<typeof applyXlsxPivotOptions>[2];
  'sheet.setPivotGroupCollapsed':Parameters<typeof applyXlsxPivotGroup>[2];
  'sheet.filterPivotSlicer':Parameters<typeof applyXlsxPivotSlicerFilter>[2];
  'sheet.filterPivotField':Parameters<typeof applyXlsxPivotFieldFilter>[2];
  'sheet.insertTableSlicer':Parameters<typeof insertTableSlicer>[2];
  'sheet.editSlicer':Parameters<typeof editSheetSlicer>[2];
  'sheet.insertPivotSlicer':Parameters<typeof insertXlsxPivotSlicer>[2];
  'sheet.revisePivotFields':Parameters<typeof planXlsxPivotRevision>[1] & {sheetId:string};
  'sheet.refreshPivotCache':Parameters<typeof planXlsxPivotRevision>[1] & {sheetId:string};
  'sheet.saveWhatIfScenario':Parameters<typeof applyXlsxWhatIf>[1] & {sheetId:string};
  'sheet.applyWhatIfScenario':Parameters<typeof applyXlsxWhatIf>[1] & {sheetId:string};
  'sheet.createWhatIfTable':Parameters<typeof applyXlsxWhatIf>[1] & {sheetId:string};
  'sheet.applyGoalSeek':Parameters<typeof applyXlsxWhatIf>[1] & {sheetId:string};
  'sheet.editFormulaGroup':Parameters<typeof editXlsxFormulaGroup>[2];
};
export type SourceEdit = SourceCommand | {
  [K in keyof CustomEdits]:CustomEdits[K] & {kind:K}
}[keyof CustomEdits];

export function matchesKind<T extends {kind:string},K extends T['kind']>(edit:T,...kinds:readonly K[]):edit is T & {kind:K} {
  return kinds.some(kind=>kind===edit.kind);
}

function isRegisteredEdit(command:import('./commands.js').SingleEdit):command is Extract<import('./commands.js').SingleEdit,{kind:SourceCommand['kind']}> {
  return isSourceKind(command.kind);
}

export function xlsxSourceEdit(command: import('./commands.js').SingleEdit, filePath: string, workbook: SpreadsheetSnapshot, formulaEnvironment: CalculationContext | undefined, options: SourceOptions = {}) {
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
      if(revision.queryRows)layoutQueryOutput(entries,workbook,command.sheetId,revision.plans[0].location,true,revision.queryRows);
    },
  };
  if (command.kind==='sheet.editFormulaGroup') return {
    nodeId:`xlsx:worksheet:${command.sheetId}:formula-group:${command.master}`,property:'groupedFormula',
    apply:(entries: Map<string, Uint8Array>)=>editXlsxFormulaGroup(entries,workbook,command),
  };
  if (matchesKind(command,'sheet.saveWhatIfScenario','sheet.applyWhatIfScenario','sheet.createWhatIfTable','sheet.applyGoalSeek')) return {
    nodeId: `xlsx:worksheet:${command.sheetId}:what-if`,property:'whatIf',
    apply: (entries: Map<string, Uint8Array>) => applyXlsxWhatIf(entries,command,workbook,formulaEnvironment),
  };
  if (matchesKind(command,'workbook.replaceLinkedWorkbook', 'workbook.refreshLinkedWorkbook')) return {
    nodeId: `xlsx:external-workbook:${command.part}`, property: 'externalWorkbook',linked:true as const,
    apply: (entries: Map<string, Uint8Array>) => editLinkedWorkbook(entries, workbook, command, filePath),
  };
  if (command.kind === 'sheet.setQueryTableRange') return {
    nodeId: `xlsx:worksheet:${command.sheetId}:query:${command.part}`, property: 'range',
    apply: (entries: Map<string, Uint8Array>) => editLinkedQueryRange(entries, workbook, command),
  };
  if (command.kind === 'sheet.sortRange') return {
    nodeId: `xlsx:worksheet:${command.sheetId}:sort`,
    property: 'sortState',
    apply: (entries: Map<string, Uint8Array>) => applyXlsxCommand(entries, command),
  };
  if (command.kind === 'sheet.manageStructuredTable') return {
    nodeId: `xlsx:worksheet:${command.sheetId}:table:${command.tableId ?? command.name}`,
    property: 'structuredTable',
    apply: (entries: Map<string, Uint8Array>) => applyXlsxStructuredTableCommand(entries, command),
  };
  if (command.kind === 'sheet.moveRange' || command.kind === 'sheet.copyRange') return {
    nodeId: `xlsx:worksheet:${command.destinationSheetId}:${command.kind === 'sheet.moveRange' ? 'cut' : 'paste'}:${command.destinationCell}`,
    property: command.kind === 'sheet.moveRange' ? 'moveRange' : 'copyRange',
    apply: (entries: Map<string, Uint8Array>) => applyXlsxCommand(entries, command),
  };
  if (matchesKind(command,'workbook.addSheet', 'workbook.copySheet', 'workbook.deleteSheet', 'sheet.setTabColor', 'sheet.setOutline')) return {
    nodeId: 'sheetId' in command && command.sheetId ? `xlsx:worksheet:${command.sheetId}` : 'xlsx:workbook',
    property: command.kind.split('.')[1], apply: (entries: Map<string, Uint8Array>) => applyXlsxCommand(entries, command),
  };
  if (command.kind === 'workbook.renameSheet') return {
    nodeId: `xlsx:worksheet:${command.sheetId}`, property: 'name',
    apply: (entries: Map<string, Uint8Array>) => applyXlsxCommand(entries, command, { ...optionalField('workbookName', String(filePath).split(/[\\/]/u).at(-1)) }),
  };
  if (matchesKind(command,'workbook.importDelimitedSheet', 'workbook.importWorksheet', 'workbook.createChartDashboard')) return {
    nodeId: 'xlsx:workbook:structure', property: 'worksheets',
    apply: (entries: Map<string, Uint8Array>) => applyXlsxCommand(entries, command),
  };
  if (matchesKind(command,'sheet.insertRows', 'sheet.deleteRows', 'sheet.insertColumns', 'sheet.deleteColumns', 'sheet.moveRows', 'sheet.moveColumns')) return {
    nodeId: `xlsx:worksheet:${command.sheetId}:grid`, property: command.kind.endsWith('Rows') ? 'rows' : 'columns',
    apply: (entries: Map<string, Uint8Array>) => applyXlsxCommand(entries, command),
  };
  if (command.kind === 'sheet.insertCells' || command.kind === 'sheet.deleteCells') return {
    nodeId: `xlsx:worksheet:${command.sheetId}:grid`, property: command.kind.split('.')[1],
    apply: (entries: Map<string, Uint8Array>) => applyXlsxCommand(entries,command),
  };
  if (command.kind === 'sheet.setBackgroundImage') return {
    nodeId: `xlsx:worksheet:${command.sheetId}`, property: 'backgroundImage',
    apply: (entries: Map<string, Uint8Array>) => applyXlsxCommand(entries,command),
  };
  if (matchesKind(command,'sheet.setComment','sheet.deleteComment','sheet.setCommentLayout','sheet.addThreadedComment',
      'sheet.deleteThreadedComment','sheet.setThreadedCommentText','sheet.setThreadedCommentDone')) return {
    nodeId: `xlsx:worksheet:${command.sheetId}:review:${('commentId' in command ? command.commentId : undefined) ?? ('parentId' in command ? command.parentId : undefined) ?? ('cell' in command ? command.cell : undefined)}`,
    property: annotationEdits.get(command.kind), apply: (entries: Map<string, Uint8Array>) => applyXlsxCommand(entries, command),
  };
  if (matchesKind(command,'workbook.setSecurity','sheet.setProtection','sheet.setProtectedRanges')) return {
    nodeId: command.kind === 'workbook.setSecurity' ? 'xlsx:workbook' : 'xlsx:worksheet:' + command.sheetId,
    property: command.kind === 'sheet.setProtectedRanges' ? 'protectedRanges' : 'protection',
    apply: (entries: Map<string, Uint8Array>) => applyXlsxCommand(entries, command),
  };
  if (command.kind === 'sheet.setRangeStyle') return {
    nodeId: `xlsx:range-format:${command.sheetId}:${command.range}`,
    property: 'style', apply: (entries: Map<string, Uint8Array>) => applyXlsxRangeStyleEdit(entries, command),
  };
  if(command.kind==='workbook.setFinal')return {
    nodeId:'xlsx:workbook:document-properties',property:'final',apply:(entries: Map<string,Uint8Array>)=>{
      if(typeof command.final!=='boolean')throw new TypeError('定稿状态无效');
      // Resolve relationships from the current trees, including unsaved changes to content types.
      return applyOoxmlCustomPropertyCommand(entries,{name:'_MarkAsFinal',valueType:'bool',value:true,remove:!command.final},
        {model:readXlsxPackageGraph(entries),...optionalField('xmlParts', xlsxPartDrafts(entries))});
    },
  };
  if (command.kind === 'workbook.setThemeColors') return {
    nodeId: 'xlsx:workbook:theme', property: 'themeColors', apply: (entries: Map<string, Uint8Array>) => applyXlsxThemeColors(entries, command),
  };
  if (command.kind === 'sheet.setPrintSettings') return {
    nodeId: `xlsx:worksheet:${command.sheetId}:print`, property: 'printSettings',
    apply: (entries: Map<string, Uint8Array>) => applyXlsxWorksheetPrintSettingsEdit(entries, command),
  };
  if (command.kind === 'sheet.setCellCheckbox') return {
    nodeId: 'xlsx:cell:'+command.sheetId+':'+command.cell, property:'control',
    apply: (entries: Map<string, Uint8Array>) => applyXlsxCommand(entries, command),
  };
  if (command.kind === 'sheet.insertCellImage') return {
    nodeId: `xlsx:cell:${command.sheetId}:${command.cell}`, property: 'cellImage',
    apply: (entries: Map<string, Uint8Array>) => {
      const content = lookupCell(workbook, command)?.content;
      const replaced = !!content && typeof content==='object' && 'kind' in content && content.kind==='sharedString';
      applyXlsxCommand(entries, command);
      if (replaced) syncDeclaredSharedStringCount(entries);
    },
  };
  if (matchesKind(command,'sheet.deleteFormControl','sheet.setFormControlLink','sheet.setFormCheckboxState','sheet.setFormControlProperties','sheet.setFormControlValue')) return {
    nodeId: `xlsx:worksheet:${command.sheetId}:control:${command.controlId}`,
    property: command.kind === 'sheet.setFormControlLink' ? 'linkedCell' :
      command.kind === 'sheet.setFormCheckboxState' ? 'checked' : 'control',
    form:true, apply: (entries: Map<string, Uint8Array>,stageFormCell?: (cell: ControlCell) => void) => applyXlsxCommand(entries,prepareXlsxFormControl(workbook,command),{...optionalField('stageFormCell', stageFormCell)}),
  };
  if (matchesKind(command,'sheet.setHyperlink','sheet.deleteHyperlink')) return {
    nodeId: `xlsx:worksheet:${command.sheetId}:link:${command.range}`, property:'hyperlink', apply: (entries: Map<string, Uint8Array>)=>applyXlsxCommand(entries,command),
  };
  if (matchesKind(command,'sheet.addImage','sheet.groupDrawings','sheet.addShape','sheet.addTextBox','sheet.addWordArt','sheet.addFormCheckbox','sheet.addFormControl','sheet.addCamera','sheet.addFileAttachment','sheet.copyChart')) return {
    nodeId: `xlsx:worksheet:${command.sheetId}`, property: 'drawings',
    apply: (entries: Map<string, Uint8Array>) => applyXlsxCommand(entries, command.kind === 'sheet.addFormControl'
      ? { ...command, columnDigitWidth: workbook.columnDigitWidth } : command),
  };
  if (matchesKind(command,'sheet.setDrawingAnchor','sheet.setDrawingCrop','sheet.replaceDrawingImage','sheet.setDrawingAlternativeText')) return {
    nodeId: `xlsx:${command.drawingId}`, property: command.kind === 'sheet.setDrawingAnchor' ? 'anchor'
      : command.kind === 'sheet.setDrawingCrop' ? 'crop' : command.kind === 'sheet.replaceDrawingImage' ? 'media' : 'alternativeText',
    apply: (entries: Map<string, Uint8Array>) => applyXlsxCommand(entries, command.kind === 'sheet.setDrawingAnchor'
      ? { ...command, columnDigitWidth: workbook.columnDigitWidth } : command),
  };
  if (command.kind==='sheet.setShapeText') return {nodeId:`xlsx:${command.drawingId}`,property:'text',
    apply:(entries: Map<string, Uint8Array>)=>applyXlsxCommand(entries,command)};
  if (command.kind==='sheet.setDrawingAppearance') return {nodeId:`xlsx:${command.drawingId}`,property:'appearance',
    apply:(entries: Map<string, Uint8Array>)=>applyXlsxCommand(entries,command)};
  if (command.kind==='sheet.setDrawingRotation') return {nodeId:`xlsx:${command.drawingId}`,property:'rotation',
    apply:(entries: Map<string, Uint8Array>)=>applyXlsxCommand(entries,command)};
  if (matchesKind(command,'sheet.insertSparkline','sheet.setSparklineGroup','sheet.deleteSparklineGroup','sheet.setSparklineType')) return {
    nodeId: `xlsx:worksheet:${command.sheetId}${'groupId' in command && command.groupId ? ':' + command.groupId : ''}`,
    property: command.kind === 'sheet.setSparklineType' ? 'sparklineType' : 'sparklines',
    apply: (entries: Map<string, Uint8Array>) => applyXlsxCommand(entries,command),
  };
  if (command.kind === 'sheet.refreshChartCaches') return {
    nodeId: `xlsx:${command.drawingId}`, property: 'chartCaches', apply: (entries: Map<string, Uint8Array>) => applyXlsxCommand(entries,command),
  };
  if (command.kind === 'sheet.refreshWorksheetCharts') return {
    nodeId: `xlsx:worksheet:${command.sheetId}`, property: 'chartCaches', apply: (entries: Map<string, Uint8Array>) => applyXlsxCommand(entries, command),
  };
  if (matchesKind(command,'sheet.addChart', 'sheet.moveChartToSheet', 'sheet.createPivotChart', 'sheet.updateChartSeries', 'sheet.setChartType', 'sheet.setChartCategoryAxis',
    'sheet.setChartTrendline', 'sheet.setChartSecondaryAxis', 'sheet.setChartAxisScale', 'sheet.setChartLegend', 'sheet.setChartTitle', 'sheet.setChartDisplay', 'sheet.setChartSource', 'sheet.setChartElements','sheet.setChartAppearance', 'sheet.setChartSelection',
    'sheet.setChartDataLabels', 'sheet.setChartErrorBars')) return {
    nodeId: 'drawingId' in command && command.drawingId ? `xlsx:${command.drawingId}` : `xlsx:worksheet:${command.sheetId}`,
    property: command.kind.startsWith('sheet.setChart') ? command.kind.slice('sheet.setChart'.length, 'sheet.setChart'.length + 1).toLowerCase()
      + command.kind.slice('sheet.setChart'.length + 1) : 'drawingId' in command && command.drawingId ? 'series' : 'drawings',
    apply: (entries: Map<string, Uint8Array>) => applyXlsxCommand(entries, command, { ...optionalField('workbookName', String(filePath).split(/[\\/]/u).at(-1)) }),
  };
  if (matchesKind(command,'workbook.upsertDefinedName','workbook.deleteDefinedName') && command.scopeSheetId && /^_xlnm\.(?:Print_Area|Print_Titles)$/u.test(command.name ?? '')) {
    const edit: XlsxDefinedNameEdit = command.kind === 'workbook.deleteDefinedName' ? {...command,kind:'deleteDefinedName'} : {...command,kind:'upsertDefinedName'};
    return {
      nodeId: `xlsx:worksheet:${command.scopeSheetId}:print:${command.name}`, property: 'definedName',
      apply: (entries: Map<string, Uint8Array>) => applyXlsxDefinedNameEdit(entries, edit),
    };
  }
  if (matchesKind(command,'workbook.upsertDefinedName','workbook.moveDefinedNameScope','workbook.renameDefinedName','workbook.deleteDefinedName')) {
    return {
      nodeId: `xlsx:defined-name:${command.scopeSheetId ?? 'workbook'}:${command.name}`,
      property: 'definedName',
      apply: (entries: Map<string, Uint8Array>) => {
        if (!matchesKind(command,'workbook.moveDefinedNameScope','workbook.renameDefinedName')) return applyXlsxCommand(entries,command);
        const parts = applyXlsxDefinedNameEdit(entries,command.kind==='workbook.moveDefinedNameScope' ? {...command,kind:'moveDefinedNameScope'} : {...command,kind:'renameDefinedName'});
        if (parts.length) invalidateXlsxCalculationChain(entries);
      },
    };
  }
  if (!isRegisteredEdit(command)) return undefined;
  const descriptor = registeredCommands.get(command.kind);
  if (!descriptor) return undefined;
  const target = descriptor.scope === 'workbook' ? workbookReceipt(workbook.workbook, command)
    : worksheetReceipt(workbook, command);
  return { ...target, apply: (entries: Map<string, Uint8Array>) => applyXlsxCommand(entries, command, options) };
}

function workbookReceipt(workbook: SpreadsheetSnapshot['workbook'], command: SourceCommand) {
  const property = workbookProperties.get(command.kind) ?? command.kind.split('.')[1];
  let target: XlsxExternalReferenceModel | XlsxConnectionModel | XlsxPivotCacheModel | XlsxCustomWorkbookViewModel | undefined;
  if (property === 'connections' && 'connectionId' in command) target = workbook.connections.find((item) => item.connectionId === command.connectionId);
  if (property === 'pivotCaches' && 'cacheId' in command) target = workbook.pivotCaches.find((item) => item.cacheId === command.cacheId);
  if (property === 'externalReferences' && 'externalReferenceId' in command) target = workbook.externalReferences.find((item) => item.id === command.externalReferenceId);
  if (property === 'customWorkbookViews' && 'guid' in command && typeof command.guid === 'string') {
    const guid = command.guid.toUpperCase();
    target = workbook.customWorkbookViews.find((item) => item.guid?.toUpperCase() === guid);
  }
  return {
    nodeId: target?.id ? 'xlsx:' + target.id : workbook.meta.nodeId,
    property,
  };
}

function worksheetReceipt(workbook: SpreadsheetSnapshot, command: SourceCommand) {
  const sheetKey = 'sheet' in command ? command.sheet : undefined;
  const sheetId = ('sheetId' in command ? command.sheetId : undefined) ?? ('destinationSheetId' in command ? command.destinationSheetId : undefined)
    ?? workbook.workbook.sheets.find((sheet) => sheet.name === sheetKey || sheet.id === sheetKey)?.id;
  if (!sheetId || typeof sheetId!=='string') throw new Error('XLSX worksheet was not found: ' + (sheetKey ?? command.kind));
  const worksheet = workbook.worksheets.get(sheetId);
  const cell = 'cell' in command && typeof command.cell === 'string' ? formatXlsxCellReference(parseXlsxCellReference(command.cell)) : undefined;
  const target = 'drawingId' in command ? command.drawingId : 'tableId' in command ? command.tableId : undefined;
  return {
    nodeId: cell && sheetId ? 'xlsx:cell:' + sheetId + ':' + cell
      : target ? 'xlsx:' + target : worksheet?.meta.nodeId ?? 'xlsx:worksheet:' + sheetId,
    property: worksheetProperties.get(command.kind) ?? command.kind.split('.')[1],
  };
}
