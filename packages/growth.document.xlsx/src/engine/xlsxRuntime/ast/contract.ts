import { XLSX_COMMAND_CATALOG } from '../spreadsheet/commandProtocol.js';

const additions = [
  'document.batch','document.removeDigitalSignatures','document.setConformance',
  'sheet.appendRecord','sheet.applyGoalSeek','sheet.applyWhatIfScenario','sheet.autoSumSelection',
  'sheet.categorizedSubtotal','sheet.consolidateRanges','sheet.createPivotTable','sheet.createWhatIfTable',
  'sheet.editFormulaGroup','sheet.filterPivotField','sheet.filterPivotSlicer','sheet.filterPivotTimeline',
  'sheet.insertPivotSlicer','sheet.manageStructuredTable','sheet.recalculate','sheet.refreshPivotCache',
  'sheet.revisePivotFields','sheet.saveWhatIfScenario','sheet.setAutoFilterColumn',
  'sheet.setPivotGroupCollapsed','sheet.setQueryTableRange','workbook.captureRtd','workbook.moveDefinedNameScope',
  'workbook.refreshLinkedWorkbook','workbook.replaceLinkedWorkbook','workbook.setThemeColors','workbook.copyWorksheetFrom',
];

// A source anchor is provenance, never a second mutable representation.
export const xlsxOwnership = Object.freeze({
  workbook: Object.freeze(['sheets','definedNames','properties','calculation','protection','views','connections']),
  worksheet: Object.freeze(['dimensions','rows','columns','mergedRanges','tables','filters','validations','conditionalFormatting',
    'hyperlinks','comments','printSettings','pageBreaks','sheetView','protection','drawings','sparklineGroups','pivotTables']),
  cell: Object.freeze(['content','formula','styleIndex','metadata','valueMetadata']),
  style: Object.freeze(['numberFormat','font','fill','border','alignment','protection']),
  theme: Object.freeze(['colors','fonts','effects']),
  drawing: Object.freeze(['anchor','crop','rotation','media','alternativeText','series','control','linkedCell','attachment']),
  readOnly: Object.freeze(['sourceEntries','sourceParts','rawXml','xmlParts','workbookAst','sourceTree','gridEdits',
    'resourceHandle','sourceSpan','sourceSha256','changedNodeIds','dirtyNodeIds','changedParts','linkIndex','xml']),
});
const features = Object.freeze(['typedCells','astQueries','cellPreconditions','atomicBatches','preparedEdits']);
export const xlsxProtocol = Object.freeze({
  modelVersion:1, commandVersion:1, ownership:xlsxOwnership, accepts:Object.freeze([0,1]), features,
  limits:Object.freeze({ batch:1000, read:100, summary:32 }),
});

export const xlsxCommands = Object.freeze([...new Set([
  ...XLSX_COMMAND_CATALOG.map((item:{kind:string}) => item.kind), ...additions,
])].sort().map(kind => {
  const service = kind === 'workbook.copyWorksheetFrom';
  const restricted = kind === 'workbook.importWorksheet';
  return Object.freeze({kind, headless: !service, human: !restricted, agent: !restricted,
    ...(restricted ? {reason:'The document service resolves an authorized copyWorksheetFrom source.'}
      : service ? {reason:'Requires two authorized document sessions.'} : {})});
}));

// Version zero is the unversioned local history format. Both versions use
// the same cell and range addressing. Never guess at required extensions.
export function checkXlsxProtocol(command:{kind?:unknown; commandVersion?:unknown; requires?:unknown}) {
  if (!command || typeof command.kind !== 'string') throw new TypeError('Invalid XLSX command');
  if (command.commandVersion !== undefined && command.commandVersion !== 0 && command.commandVersion !== 1 ||
    command.requires !== undefined && (!Array.isArray(command.requires) ||
      command.requires.some(x => typeof x !== 'string' || !features.includes(x)))) {
    throw Object.assign(new Error('Unsupported XLSX command version or required feature'), {code:'XLSX_UNSUPPORTED_PROTOCOL'});
  }
}

export function summarizeXlsxChange(change:{changed:boolean; changedParts?:string[]; changedNodeIds?:string[];referenceChanges?:readonly unknown[];imports?:readonly unknown[]}) {
  const parts = change.changedParts ?? [], nodes = change.changedNodeIds ?? [];
  const limit = xlsxProtocol.limits.summary;
  return Object.freeze({changed:change.changed, partCount:parts.length, nodeCount:nodes.length,
    parts:Object.freeze(parts.slice(0,limit)), nodes:Object.freeze(nodes.slice(0,limit)),
    ...(change.imports?.length ? {imports:Object.freeze(change.imports.slice(0,limit))} : {}),
    referenceCount:change.referenceChanges?.length ?? 0,
    truncated: nodes.length > limit || parts.length > limit || (change.referenceChanges?.length ?? 0) > limit});
}
