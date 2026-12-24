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
import {isList} from '../spreadsheet/array.js';
import { checkRangeStyleInput } from './rangeStyle.js';
import { checkArgumentProfile,commandProfiles } from './commandProfiles.js';
import { XLSX_COMMAND_CATALOG } from '../spreadsheet/commandProtocol.js';

const additions = [
  'document.batch','document.removeDigitalSignatures','document.setConformance',
  'sheet.appendRecord','sheet.applyGoalSeek','sheet.applyWhatIfScenario','sheet.autoSumSelection',
  'sheet.categorizedSubtotal','sheet.consolidateRanges','sheet.createPivotTable','sheet.createWhatIfTable',
  'sheet.editFormulaGroup','sheet.filterPivotField','sheet.filterPivotSlicer','sheet.filterPivotTimeline',
  'sheet.insertPivotSlicer','sheet.insertTableSlicer','sheet.editSlicer','sheet.manageStructuredTable','sheet.recalculate','sheet.refreshPivotCache',
  'sheet.revisePivotFields','sheet.saveWhatIfScenario','sheet.setAutoFilterColumn',
  'sheet.setPivotCalculation','sheet.setPivotConnections','sheet.setPivotOptions','sheet.setPivotGroupCollapsed','sheet.setQueryTableRange','workbook.captureRtd','workbook.moveDefinedNameScope','workbook.renameDefinedName',
  'workbook.refreshLinkedWorkbook','workbook.replaceLinkedWorkbook','workbook.setThemeColors','workbook.setFinal','workbook.copyWorksheetFrom',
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
const features = Object.freeze(['typedCells','astQueries','cellPreconditions','atomicBatches','preparedEdits','changePages','ruleDetails','objectFields','commandAvailability','argumentProfiles','changeLog','calculation','compatibility','dependencies']);
const commandVersion = 1;
export const xlsxProtocol = Object.freeze({
  modelVersion:1, commandVersion, ownership:xlsxOwnership, accepts:Object.freeze([commandVersion]), features,
  limits:Object.freeze({ batch:1000, read:100, summary:32 }),
});

// A checkpoint may be skipped only when the command never consumes a calculation.
export function commandReadPolicy(kind:string) {
  if (['sheet.setCell','sheet.setTypedCell','sheet.setRange'].includes(kind)) return 'replace' as const;
  if (['sheet.sortRange','sheet.filterRange','sheet.removeDuplicates','sheet.textToColumns',
    'sheet.setAutoFilterColumn','sheet.categorizedSubtotal','sheet.consolidateRanges','sheet.createPivotTable',
    'sheet.refreshPivotCache','sheet.setPivotCalculation','sheet.revisePivotFields','sheet.filterPivotField','sheet.filterPivotSlicer','sheet.filterPivotTimeline'].includes(kind)) return 'current' as const;
  if (['sheet.copyCell','sheet.copyRange'].includes(kind)) return 'by-paste-mode' as const;
  if (['sheet.recalculate','workbook.recalculate','workbook.captureRtd'].includes(kind)) return 'recompute' as const;
  return 'checkpoint' as const;
}

function validateFields(command:Record<string,unknown>) {
  const fail=(field:string):never=>{throw Object.assign(new TypeError('Invalid XLSX command field '+field),
    {code:'XLSX_INVALID_ARGUMENT',field,commandKind:command.kind})};
  if(command.argumentProfile!==undefined || isList(command.requires)&&command.requires.includes('argumentProfiles'))
    checkArgumentProfile(command,fail);
  const conflicts: string[] = [];
  const inspect = (object:object, prefix:string) => {
    for (const key of xlsxOwnership.readOnly) {
      if (!prefix && key==='sourceSha256' && ['workbook.importDelimitedSheet','workbook.refreshLinkedWorkbook','workbook.replaceLinkedWorkbook'].includes(String(command.kind))) continue;
      if (Object.hasOwn(object,key)) conflicts.push(prefix+key);
    }
  };
  inspect(command,'');
  for (const key of ['style','anchor','colors','drawing','content','formula','image','rule','protection','theme','media']) {
    const value = command[key];
    if (value && typeof value === 'object') inspect(value,key+'.');
  }
  const unsupported = command.kind === 'sheet.setTypedCell' ? ['value']
    : command.kind === 'sheet.setCell' ? ['content'] : command.kind === 'sheet.setRange' ? ['value','content','formula'] : [];
  for (const key of unsupported) if (Object.hasOwn(command,key)) conflicts.push(key);
  if(conflicts.length) throw Object.assign(new Error('Conflicting XLSX representations · '+conflicts.join(', ')),
    {code:'XLSX_OWNERSHIP_CONFLICT',fields:conflicts});

  const text=(key:string)=>{if(typeof command[key]!=='string'||!command[key])fail(key)};
  const scalar=(value:unknown)=>value===null||typeof value==='string'||typeof value==='boolean'||Number.isFinite(value);
  for (const key of ['sheet','sheetId','sourceSheetId','destinationSheetId','cell','startCell','destinationCell','sourceCell'])
    if (command[key]!==undefined) text(key);
  const object=(value:unknown):value is Record<string,unknown>=>!!value && typeof value==='object' && !isList(value);
  for(const key of ['hasHeader','caseSensitive','allowBlank','showErrorMessage','stopIfTrue'])
    if(command[key]!==undefined && typeof command[key]!=='boolean')fail(key);
  if(command.preconditions!==undefined && (!isList(command.preconditions) || command.preconditions.length>1000 ||
      !command.preconditions.every(item=>object(item) && typeof item.sheetId==='string' && typeof item.cell==='string' &&
        (item.handle===undefined||typeof item.handle==='string') && (item.locator===undefined||typeof item.locator==='string') &&
        (item.exists===undefined||typeof item.exists==='boolean'))))fail('preconditions');
  if(['sheet.setCell','sheet.setTypedCell'].includes(String(command.kind)) && command.formula!=null &&
    (!object(command.formula)||typeof command.formula.kind!=='string'||
     command.formula.text!==undefined&&typeof command.formula.text!=='string'))fail('formula');
  switch(command.kind) {
    case 'document.batch':
      if (!isList(command.commands)||!command.commands.length||command.commands.length>xlsxProtocol.limits.batch)fail('commands');
      break;
    case 'sheet.setCell':
      text('cell');
      if (command.value!==undefined&&!scalar(command.value))fail('value');
      break;
    case 'sheet.setTypedCell':
      text('cell');
      if (!command.content||typeof command.content!=='object'||isList(command.content))fail('content');
      break;
    case 'sheet.setRange':
      text('startCell');
      const rows=command.values;
      const first=isList(rows)?rows[0]:undefined;
      if(!isList(rows)||!isList(first)||!first.length||!rows.every(row=>isList(row)&&
        row.length===first.length&&row.every(scalar)))fail('values');
      break;
    case 'sheet.copyCell':case 'sheet.moveCell':
      text('sourceCell');text('destinationCell');break;
    case 'sheet.copyRange':case 'sheet.moveRange':
      text('range');text('destinationCell');break;
    case 'sheet.sortRange':
      text('range');
      if(!isList(command.keys)||!command.keys.length||command.keys.some(k=>!object(k)||!Number.isSafeInteger(k.column)||
         k.order!==undefined&&k.order!=='ascending'&&k.order!=='descending'))fail('keys');
      break;
    case 'sheet.setRangeStyle':
      text('range');
      checkRangeStyleInput(command,fail);
      break;
    case 'sheet.setComment':
      text('cell');if(!object(command.text))fail('text');break;
    case 'workbook.renameDefinedName':
      text('name');text('newName');if(command.scopeSheetId!==undefined)text('scopeSheetId');break;
    case 'workbook.upsertDefinedName':
      text('formula');text('name');break;
    case 'workbook.setProperties':
      if (command.dateSystem!==undefined && command.dateSystem!=='1900' && command.dateSystem!=='1904') fail('dateSystem');
      break;
    case 'workbook.addSheet':case 'workbook.renameSheet':
      text('name');break;
    case 'sheet.insertRows':case 'sheet.insertColumns':case 'sheet.deleteRows':case 'sheet.deleteColumns':
      if(!Number.isSafeInteger(command.count)||Number(command.count)<1)fail('count');
  }
}

export const xlsxCommands = Object.freeze([...new Set([
  ...XLSX_COMMAND_CATALOG.map((item) => item.kind), ...additions,
])].sort().map(kind => {
  const service = kind === 'workbook.copyWorksheetFrom';
  const restricted = kind === 'workbook.importWorksheet';
  const descriptor=XLSX_COMMAND_CATALOG.find((entry)=>entry.kind===kind);
  const policy=commandReadPolicy(kind);
  return Object.freeze({kind, readPolicy:policy, ...commandProfiles(kind),
    versions:xlsxProtocol.accepts,permission:service?'read-source/write-target':restricted?'internal':'write',
    calculation:descriptor?.invalidatesCalculation||policy==='recompute'?'invalidate':'check-dependencies',
    writes:kind.startsWith('sheet.')?'worksheet-and-dependents':'workbook-and-dependents',
    inverse:'transaction-snapshot',precondition:service?'source-and-target-revisions':'active-revision',
     headless: !service, human: !restricted, agent: !restricted,
    ...(restricted ? {reason:'The document service resolves an authorized copyWorksheetFrom source.'}
      : service ? {reason:'Requires two authorized document sessions.'} : {})});
}));

// Local and serialized edits share the same contract. Omission selects the current version.
export function checkXlsxProtocol(command:{kind?:unknown; commandVersion?:unknown; requires?:unknown; argumentProfile?:unknown}) {
  if (!command || typeof command.kind !== 'string') throw new TypeError('Invalid XLSX command');
  if (command.commandVersion !== undefined && command.commandVersion !== xlsxProtocol.commandVersion ||
    command.requires !== undefined && (!isList(command.requires) ||
      command.requires.some(x => typeof x !== 'string' || !features.includes(x)))) {
    throw Object.assign(new Error('Unsupported XLSX command version or required feature'), {code:'XLSX_UNSUPPORTED_PROTOCOL'});
  }
  validateFields(command);
}

export function summarizeXlsxChange(change:{changed:boolean; changedParts?:readonly string[]; changedNodeIds?:readonly string[];referenceChanges?:readonly unknown[];imports?:readonly unknown[]}) {
  const parts = change.changedParts ?? [], nodes = change.changedNodeIds ?? [];
  const limit = xlsxProtocol.limits.summary;
  return Object.freeze({changed:change.changed, partCount:parts.length, nodeCount:nodes.length,
    parts:Object.freeze(parts.slice(0,limit)), nodes:Object.freeze(nodes.slice(0,limit)),
    ...(change.imports?.length ? {imports:Object.freeze(change.imports.slice(0,limit))} : {}),
    referenceCount:change.referenceChanges?.length ?? 0,
    truncated: nodes.length > limit || parts.length > limit || (change.referenceChanges?.length ?? 0) > limit});
}
