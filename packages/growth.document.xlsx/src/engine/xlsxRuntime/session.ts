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
import { optionalField, omitUndefined } from '@mokrew/contracts/field-values';
import {documentTarget} from '@mokrew/contracts/document-review';
import type { EditState, TransactionOptions, TransactionResult, GridProbe } from './editor/transaction.js';
import type { ReviewContext } from '@mokrew/document/native';
import type {DocumentFields} from '@mokrew/contracts/document-engine';
import type {SingleEdit,SpreadsheetEdit,BatchEdit} from './editor/commands.js';
import type {SpreadsheetSnapshot} from './spreadsheet/spreadsheetTypes.js';
import {isList} from './spreadsheet/array.js';
import { missingArrayProblem, requireArrayFormulas } from './spreadsheet/missingArray.js';
import { reviewWorkbook } from './compatibility/review.js';
import { checkWorkbookSave, checkOpaqueValues } from './compiler/saveChecks.js';
import { relocatedCommands, workbookRelocation } from './ast/relocation.js';
import { calculateTrial } from './compatibility/calculationTrial.js';
import { WorkbookDisplayWindow } from './render/workbookTarget.js';
import { sheetAddress } from '@mokrew/document/sheet-layout';
import { cellAccess,workbookIsFinal } from './ast/protectionView.js';
import { changesWorkbookStructure,protectedSheetCommand } from './spreadsheet/protection.js';
import { formulaContextKey, manualCalculationPending } from './spreadsheet/formulaSnapshot.js';
import { planXlsxSmartFill } from './ast/smartFill.js';
import { blankRowPlan } from './ast/blankRows.js';
import { xlsxImageIssue,xlsxThumbnail } from './spreadsheet/mediaResources.js';
import { removableObjects, worksheetPicture } from './ast/removableObjects.js';
import { worksheetOrganization } from './ast/sheetOrganization.js';
import { scalarValue, calculationStatus } from './ast/agentView.js';
import { selectionRanges, summarizeXlsxSelection } from './ast/selectionView.js';
import { cellOffset as summaryCellOffset, rowOffset as summaryOffset, cellAt as summaryCell } from './ast/gridIndex.js';
import { serialize as encodeCommand } from 'node:v8';
import { createBlankXlsxParts } from '../../blank.js';
import { exportDelimited } from './render/delimited.js';
import { ooxmlResourceStatus } from '@mokrew/document/opc/opc/package';
import { nextDocumentGuid } from '@mokrew/document/opc/opc/documentIdentifier';
import { ooxmlContentTypeForPart, parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { decryptOfficeOpenXmlPackage, encryptOfficeOpenXmlPackage } from '@mokrew/document/opc/ooxml/encryption';
import { normalizePartPath } from '@mokrew/document/opc/projection/pathUtils';
import { summarizeXlsxChange, checkXlsxProtocol, xlsxCommands, xlsxProtocol } from './ast/contract.js';
import { lookupCell, advanceHandles } from './editor/handles.js';
import { scalarFailure, validateScalarInput } from './editor/workbook.js';
import { compatibilityPage, compatibilitySummary } from './compatibility/summary.js';
import { cellFormulaRisks } from './compatibility/formulas.js';
import { historyBudget, historyCharge } from './ast/historyBudget.js';
import { createCalculationRecord, changeLog } from './ast/sessionRecords.js';
import { openXlsxPackage } from './parser/package.js';
import { gridExpansionPlan, applyXlsxTransaction, validateDocumentBatch, validationFingerprint } from './editor/transaction.js';
import { parseXlsxWorkbookAst } from './parser/workbook.js';
import { xlsxPreviewSource } from './opc/partTrees.js';
import { projectDeferredPrint } from './preview/index.js';
import { withoutExcelRevisionPointer } from './compiler/revisionPointer.js';
import { materializeXlsxWorkbookAst } from './compiler/workbook.js';
import { compileXlsxArchive, recompressXlsxArchive, xlsxCompileReport } from './compiler/package.js';
import { projectXlsxWorkbookAst, readXlsxWorkbookAstPage } from './render/workbookProjection.js';
import { exposeXlsxSnapshot, exposeXlsxChange } from './ast/workbookAst.js';
import { readWorkbookView } from './render/workbenchProjection.js';
import { readXlsxAgentSelection, readXlsxAgentView } from './ast/agentView.js';
import { readXlsxRangeSharing } from './ast/shareRange.js';
import { readXlsxSurveyIntake } from './editor/surveyIntake.js';
import { planTextConnectionImport } from './spreadsheet/textConnection.js';
import { readXlsxXmlMap } from './spreadsheet/xmlMappedFields.js';
import { projectXlsxSourceParts } from './editor/sourceTransaction.js';
import { bindXlsxDomainEdits } from './opc/workbookPartEdits.js';
import { sheetDependencies } from './ast/sheetDependencies.js';
import { exportXlsxWorksheetCopy } from './spreadsheet/worksheetTransfer.js';
import { readForeignClipboardSource, planForeignClipboardPaste } from './ast/foreignClipboard.js';
import { auditXlsxWorkbook } from './spreadsheet/workbookAudit.js';
import { recalculateXlsxAst } from './ast/calculation.js';
import { readXlsxRtdFeed, xlsxRtdReferences } from './spreadsheet/realTimeFeed.js';
import { readXlsxDataTool } from './ast/dataToolsView.js';
import { readXlsxRecordForm } from './ast/recordForm.js';
import { readXlsxAnalysisTool } from './ast/analysisTools.js';
import { readXlsxPivotTool } from './ast/pivotTool.js';
import { readXlsxPivotFieldFilter, readXlsxPivotRevision } from './ast/pivotRevision.js';
import { readXlsxPivotSlicerOptions } from './spreadsheet/pivotSlicerEditor.js';
import { retainWorkbookCompatibilityLexicals } from './spreadsheet/compatibilitySource.js';
import { validXlsxObjectSeed, xlsxObjectIdentityAllocation } from './spreadsheet/objectIdentity.js';
import { maximumXlsxSheetId, reserveXlsxWorkbookSheetIds, xlsxWorkbookSheetIdCeiling } from './spreadsheet/sheetIdentity.js';
import { workbookCompatibilityInspection } from './spreadsheet/compatibilityInspection.js';
import { workbookPackageInspection } from './spreadsheet/packageInspection.js';
import { documentFormat } from '@mokrew/contracts/file-format';
import { extname } from 'node:path';
import { createCipheriv, createDecipheriv, createHash, createHmac, randomBytes, timingSafeEqual } from 'node:crypto';
import { readXlsxValidationOptions,selectionRemovalPlan } from './ast/validationView.js';
import { readOfficeFileAttachment } from '@mokrew/document/opc/ooxml/embeddedFile';

type EncryptionOptions = NonNullable<Parameters<typeof encryptOfficeOpenXmlPackage>[1]> & {purpose?:string;signal?:AbortSignal};
type SessionOptions = TransactionOptions & Pick<EncryptionOptions,'cryptography'|'entropy'> & {
  deferredResources?:boolean;
  calculateOnOpen?:boolean;
  encryptedSource?:boolean;
  archiveLimits?:Parameters<typeof openXlsxPackage>[1];
  historyLimit?:number;
  historyByteLimit?:number;
  historyBudgets?:Parameters<typeof historyBudget>[0];
  layoutMetrics?: {substitutions?:()=>ReturnType<typeof import('@mokrew/xlsx-shared/text-layout').resolveSheetFont>[]};
};
type Revision = {id?:string;generation?:number;environmentRevision?:number};
type Transaction = TransactionResult;
type Result = Transaction['result'];
type Pending = {
  generation:number;token:string;command:SpreadsheetEdit;transaction:Transaction;actor:string;
  objectIdentities:ReturnType<typeof xlsxObjectIdentityAllocation>;
  calculation:ReturnType<typeof createCalculationRecord>;
};
type History = {
  before:EditState;after:EditState;command:SpreadsheetEdit;result:Result;
  bytes:number;charge:ReturnType<typeof historyCharge>;
};
type Audit = {kind:string;sessionId:string;generation:number;actor:string;approved:boolean;time:string;parts:number;nodes:number};
type AuditSummary = ReturnType<typeof summarizeXlsxChange>;

const officeCryptography = { createCipheriv, createDecipheriv, createHash, createHmac, timingSafeEqual };
const officeEntropy = { bytes: randomBytes };
const replayWithIdentities = 'xlsx.internal.replayWithSheetIdCeiling';
const validationPreviewCommands = new Set([
  'sheet.setCell','sheet.setRange','sheet.setTypedCell','sheet.setRangeStyle','sheet.autoSumSelection','sheet.copyCell',
  'sheet.moveCell','sheet.copyRange','sheet.moveRange','sheet.appendRecord','sheet.categorizedSubtotal','sheet.consolidateRanges','sheet.createPivotTable',
]);

function recordInput(input:unknown):input is DocumentFields {
  return input!==null && typeof input==='object' && !isList(input);
}

type WorkbookRequest=DocumentFields & {view:string;signal?:AbortSignal;expected?:Revision};
function workbookRequest(input:DocumentFields):input is WorkbookRequest {
  return typeof input.view==='string' && (input.signal===undefined || input.signal instanceof AbortSignal)
    && (input.expected===undefined || recordInput(input.expected) && typeof input.expected.id==='string'
      && Number.isSafeInteger(input.expected.generation)
      && (input.expected.environmentRevision===undefined||Number.isSafeInteger(input.expected.environmentRevision)));
}

function readOptionalText(value:unknown) {
  if(value!==undefined && typeof value!=='string')throw new TypeError('Invalid workbook text field');
  return value;
}

function queryPage(selector:DocumentFields) {
  const {scope,sheetId,offset,limit,scanLimit}=selector;
  if(typeof scope!=='string'||sheetId!==undefined&&typeof sheetId!=='string'
      ||offset!==undefined&&typeof offset!=='number'||limit!==undefined&&typeof limit!=='number'
      ||scanLimit!==undefined&&typeof scanLimit!=='number')throw new TypeError('Invalid workbook page');
  return omitUndefined({...selector,scope,sheetId,offset,limit,scanLimit});
}

function validProbe(commandKind:string,sheetId:string|undefined,parameters:DocumentFields={}):GridProbe {
  const probe:GridProbe={kind:commandKind,...optionalField('sheet', sheetId),...optionalField('sheetId', sheetId)};
  const {cell,content,value,formula}=parameters;
  if(typeof cell==='string')probe.cell=cell;
  if(value===null||typeof value==='number'||typeof value==='string'||typeof value==='boolean')probe.value=value;
  if(recordInput(formula)&&typeof formula.kind==='string')
    probe.formula={kind:formula.kind,...optionalField('text', typeof formula.text==='string'?formula.text:undefined)};
  if(recordInput(content)&&typeof content.kind==='string') {
    const v=content.value;
    probe.content={kind:content.kind,...optionalField('value', recordInput(v)||typeof v==='string'||typeof v==='number'||typeof v==='boolean'?v:undefined)};
  }
  return probe;
}

function readDataRequest(request:WorkbookRequest):Parameters<typeof readXlsxDataTool>[1] {
  const {view,sheetId,startCell,rowCount,columnCount}=request;
  if(view==='delimitedTarget') {
    if(typeof sheetId!=='string'||typeof startCell!=='string'||typeof rowCount!=='number'||typeof columnCount!=='number')
      throw new TypeError('Invalid import destination');
    return {view,sheetId,startCell,rowCount,columnCount};
  }
  if(view!=='duplicateCells'&&view!=='duplicateRows'&&view!=='textToColumns')throw new TypeError('Invalid spreadsheet tool');
  const {range,columns}=request;
  if(sheetId!==undefined&&typeof sheetId!=='string'||range!==undefined&&typeof range!=='string')
    throw new TypeError('Invalid spreadsheet tool selection');
  if(columns!==undefined&&(!isList(columns)||!columns.every(item=>typeof item===(view==='duplicateRows'?'number':'string'))))
    throw new RangeError(view==='duplicateRows'?'XLSX duplicate columns must be unique and in range':'Invalid spreadsheet tool columns');
  for(const key of ['caseSensitive','includeBlank','exact','english','hasHeader','previewSource','allowLineBreaks','trailingMinus','detectDates','reviewFormatted','collapse','allowOverwrite'])
    if(request[key]!==undefined&&typeof request[key]!=='boolean')throw new TypeError('Invalid spreadsheet tool '+key);
  for(const key of ['kind','tableId','action','delimiter','qualifier','destination','defaultType','targetDigest'])readOptionalText(request[key]);
  for(const key of ['delimiters','breaks','joinAfter','dateOrders']) {
    const list=request[key],expected=key==='breaks'||key==='joinAfter'?'number':'string';
    if(list!==undefined&&(!isList(list)||!list.every(item=>typeof item===expected)))throw new TypeError('Invalid spreadsheet tool '+key);
  }
  const smart=request.smart;
  if(smart!==undefined) {
    if(!recordInput(smart) || smart.mode!=='automatic' && smart.mode!=='kind' && smart.mode!=='keyword')
      throw new TypeError('Invalid smart split settings');
    if(smart.joined!==undefined && (!isList(smart.joined) || !smart.joined.every(k=>typeof k==='number')))
      throw new TypeError('Invalid smart split boundaries');
    if(smart.kinds!==undefined && (!isList(smart.kinds) || !smart.kinds.every(k=>k==='digit'||k==='latin'||k==='han')))
      throw new TypeError('Invalid smart split character class');
    if(smart.keywords!==undefined && (!isList(smart.keywords) || !smart.keywords.every(k=>typeof k==='string')) ||
       smart.before!==undefined && typeof smart.before!=='boolean' || smart.keep!==undefined && typeof smart.keep!=='boolean')
      throw new TypeError('Invalid smart split keyword options');
  }
  return {...omitUndefined({...request,sheetId,range}),view};
}

function agentCell(selection:object) {
  if(!('cell' in selection)||!recordInput(selection.cell)||typeof selection.cell.reference!=='string')
    throw new Error('Invalid XLSX cell selection');
  return {reference:selection.cell.reference,resultSource:selection.cell.resultSource,calculationIssue:selection.cell.calculationIssue};
}

const commandKinds=new Set(xlsxCommands.map(entry=>entry.kind));
function validateEnvelope(edit:DocumentFields) {
  checkXlsxProtocol(edit);
  const fail=(field:string):never=>{
    throw Object.assign(new TypeError('Invalid XLSX command field '+field),{
      code:'XLSX_INVALID_ARGUMENT',field,commandKind:edit.kind});
  };
  const {xlsxInteraction,validationApproval,revisionIdentity,formulaViewport}=edit;
  if(xlsxInteraction!==undefined && (!recordInput(xlsxInteraction)||typeof xlsxInteraction.id!=='string'||
      xlsxInteraction.replace!==undefined&&typeof xlsxInteraction.replace!=='boolean'))fail('xlsxInteraction');
  if(validationApproval!==undefined && (!recordInput(validationApproval)||!Number.isSafeInteger(validationApproval.generation)||
      typeof validationApproval.command!=='string'||validationApproval.proof!==undefined&&typeof validationApproval.proof!=='string'||
      validationApproval.plan!==undefined&&typeof validationApproval.plan!=='string'))
    throw new Error('The spreadsheet changed before the data validation warning was accepted');
  if(revisionIdentity!==undefined && (!recordInput(revisionIdentity)||typeof revisionIdentity.guid!=='string'||
      typeof revisionIdentity.author!=='string'||typeof revisionIdentity.dateTime!=='string'))fail('revisionIdentity');
  if(formulaViewport!==undefined && (!recordInput(formulaViewport)||typeof formulaViewport.sheetId!=='string'||
      typeof formulaViewport.reference!=='string'))fail('formulaViewport');
  if(edit.expectedColumns!==undefined && !Number.isSafeInteger(edit.expectedColumns))fail('expectedColumns');
  if(edit.sourceSha256!==undefined && typeof edit.sourceSha256!=='string')fail('sourceSha256');
  if(edit.kind==='sheet.setTypedCell' && (!recordInput(edit.content) || typeof edit.content.kind!=='string'))fail('content');
}

// Wire data enters through the registered command catalog and its protocol.
// Each command's own editor still validates workbook-dependent constraints.
function singleEdit(value:object,index=0,authorize?:SessionOptions['authorize']):value is SingleEdit {
  if(!recordInput(value)||typeof value.kind!=='string'||value.kind==='document.batch')return false;
  try {
    validateEnvelope(value);
    if (!commandKinds.has(value.kind))
      throw Object.assign(new Error('XLSX does not support edit command '+value.kind),{code:'XLSX_UNSUPPORTED_COMMAND'});
  } catch(error) {
    // Valid edits are authorized once by the transaction. Invalid envelopes
    // stop here, so their diagnostics must respect that same access check.
    if(authorize&&!authorize(value.kind))throw Object.assign(new Error('XLSX action is not authorized'),
      {code:'XLSX_FORBIDDEN',commandIndex:index,commandKind:value.kind,sheetId:value.sheetId??value.sheet,cell:value.cell??value.startCell});
    if(error instanceof Error && Object.isExtensible(error)){
      Object.assign(error,{commandIndex:index,commandKind:value.kind,
        sheetId:value.sheetId??value.sheet,cell:value.cell??value.startCell});
      if((value.kind==='sheet.setCell'||value.kind==='sheet.setTypedCell')&&
         'code' in error && error.code==='XLSX_INVALID_ARGUMENT') Object.assign(error,{retryable:false});
    }
    throw error;
  }
  return true;
}

function batchEdit(value:object,authorize?:SessionOptions['authorize']):value is BatchEdit {
  if(!recordInput(value)||value.kind!=='document.batch')return false;
  validateEnvelope(value);
  if(!isList(value.commands))return false;
  for(const [index,command] of value.commands.entries()){
    if(recordInput(command)&&command.kind==='document.batch')throw new TypeError('Nested document batches are not supported');
    if(!recordInput(command)||!singleEdit(command,index,authorize))
      throw new TypeError('Document batch command '+index+' must be an edit command object');
  }
  return true;
}

function readEdit(input:unknown,authorize?:SessionOptions['authorize']):SpreadsheetEdit {
  if(recordInput(input)&&(batchEdit(input,authorize)||singleEdit(input,0,authorize)))return input;
  throw new TypeError('Invalid XLSX command');
}

export function createXlsxDocumentSession(filePath: string, input: Uint8Array, options: SessionOptions = {}) {
  return openSession(filePath,Buffer.from(input),options);
}

export function createEmptyXlsxDocumentSession(filePath='Book1.xlsx',options: SessionOptions={}) {
  return openSession(filePath,undefined,options);
}

function openSession(filePath: string,originalBytes: Uint8Array | undefined,options: SessionOptions) {
  if (documentFormat(filePath) !== 'xlsx') throw new Error('XLSX document session requires a SpreadsheetML package extension');
  options.signal?.throwIfAborted();
  let { entries: originalEntries, physicalEntries } = originalBytes
    ? openXlsxPackage(originalBytes,options.archiveLimits,options.signal,options.deferredResources ?? options.paged===true)
    : {entries:createBlankXlsxParts(),physicalEntries:[]};
  let packageInspection = workbookPackageInspection(physicalEntries);
  let compatibilityInspection = workbookCompatibilityInspection();
  let preserveCompatibility = retainWorkbookCompatibilityLexicals(originalEntries);
  let packageSnapshot: {ast:SpreadsheetSnapshot;source:ReadonlyMap<string,Uint8Array>;entries:ReturnType<typeof materializeXlsxWorkbookAst>}|undefined;
  let sourceEntries:ReadonlyMap<string, Uint8Array> = originalEntries;
  let active:SpreadsheetSnapshot|undefined=parseXlsxWorkbookAst(sourceEntries,filePath,options);
  const book={
    get current() {
      if(!active)throw Object.assign(new Error('XLSX document session is closed'),{code:'XLSX_CLOSED'});
      return active;
    },
    set current(value:SpreadsheetSnapshot){active=value;}
  };
  // Keep the byte baseline of an untouched package. The application and
  // isolated readers resolve an explicit automatic load before publishing
  // the first revision. Inspection sessions can still inspect stored caches.
  const retainedParts = new Set<string>();
  const load = book.current.workbook.calculation;
  const missing = missingArrayProblem(book.current);
  if (!missing && options.calculateOnOpen && load?.fullCalculationOnLoad && load.mode !== 'manual') {
    options.signal?.throwIfAborted();
    const calculated = recalculateXlsxAst(book.current, { automatic: true }, options);
    options.signal?.throwIfAborted();
    book.current = calculated.ast;
    // Keep the exact write set for a later edit, including dependent sheets
    // whose caches were already current by the time the author made that edit.
    for (const path of calculated.changedParts) retainedParts.add(path);
  }
  let originalAst:SpreadsheetSnapshot|undefined=book.current;
  let handles: import("./editor/handles.js").CellHandles = new Map<string, { sheetId: string; cell: string; }>();
  // Only retain an opaque ID, generation and cause for a bounded number of
  // expired observations. No deleted cell value or worksheet is retained.
  const expiredHandles = new Map<string,{reason:string;generation:number}>();
  const switchHandles = (next: typeof handles, command?: SpreadsheetEdit) => {
    if (handles===next) return;
    const kinds=command?.kind==='document.batch' ? command.commands.map(c=>c.kind) : [command?.kind];
    for (const [id] of handles) if (!next.has(id)) {
      const reason=!command?'history-transition':kinds.length>1?'batch-replaced':
        /\.delete/u.test(command.kind)?'deleted':
        ['sheet.sortRange','sheet.removeDuplicates'].includes(command.kind)?'records-reordered':'replaced';
      expiredHandles.delete(id);
      expiredHandles.set(id,{reason,generation:validationGeneration+1});
      if (expiredHandles.size>4096) {
        const oldest=expiredHandles.keys().next();
        if(!oldest.done)expiredHandles.delete(oldest.value);
      }
    }
    for(const id of next.keys()) expiredHandles.delete(id);
    handles=next;
  };
  let pending: Pending|undefined, observationConflict: string|undefined;
  let verified:ReturnType<Pending['calculation']['finish']>|undefined;
  let evaluationEpoch=0;
  // A destination or recipient change replaces the prior dialog's proposal.
  // Keep windows independent and never leave a dormant plan alive after eviction.
  const reviewWindows=new Map<string,symbol>();
  const publications=changeLog();
  const audit:Audit[] = [];
  const historyLimit = options.historyLimit ?? 1024;
  if (historyLimit !== Infinity && (!Number.isSafeInteger(historyLimit) || historyLimit < 1)) throw new RangeError('Invalid XLSX history limit');
  const byteLimit = options.historyByteLimit ?? 64 * 1024 * 1024;
  if (byteLimit !== Infinity && (!Number.isSafeInteger(byteLimit) || byteLimit < 0)) throw new RangeError('Invalid XLSX history byte limit');
  let restoringHistory = true;
  let historyBytes = 0;
  const budget = historyBudget(options.historyBudgets);
  const releaseHistory = (item: History) => {
    historyBytes -= item.bytes;
    budget.update(item.charge,-1);
  };
  // The budget measures the actual binary encoding of replay inputs, including
  // image buffers. AST nodes are structurally shared and not charged per snapshot.
  const discardRedo = () => {
    while (history.length > cursor) { const removed=history.pop(); if(removed)releaseHistory(removed); }
  };
  let historyOffset = 0;
  const record = (kind: string,actor: string,summary: Pick<AuditSummary,"partCount"|"nodeCount">,approved=false) => {
    audit.push(Object.freeze({kind,sessionId,generation:validationGeneration,actor,approved,
      time:new Date().toISOString(),parts:summary?.partCount ?? 0,nodes:summary?.nodeCount ?? 0}));
    if (audit.length > 1024) audit.shift();
  };
  let issuedSheetIdCeiling = xlsxWorkbookSheetIdCeiling(book.current);
  let history:History[] = [];
  let cursor = 0;
  let cleanCursor = 0;
  let validationGeneration = 0;
  let environmentRevision = 0;
  const displayWindow=new WorkbookDisplayWindow();
  // Keep raw provider references and document paths out of the read protocol.
  // Same revision does not imply the same calculation inputs (e.g. INFO or RTD).
  let providerRevision = 0, lastProvider = options.formulaEnvironment?.rtd;
  const readContext = () => {
    if (lastProvider !== options.formulaEnvironment?.rtd) {
      lastProvider = options.formulaEnvironment?.rtd;
      providerRevision++;
    }
    return createHash('sha256').update(formulaContextKey(options.formulaEnvironment)).digest('base64url');
  };
  let publication:{direction:string;result:Partial<Result>} = {direction:'initial',result:{}};
  type CalculationForSave=ReturnType<typeof calculateBeforeSave>;
  type PartHashes=ReadonlyMap<string,string|true>;
  type Receipt={generation:number;outputHash:string;token:string;parts:PartHashes;calculated:CalculationForSave};
  let receipt:Receipt|undefined, saveCandidate:Receipt|undefined, savedParts:PartHashes|undefined, savedGeneration=0;
  let pendingCalculation:{root:SpreadsheetSnapshot;generation:number;environment:number;epoch:number;
    context:string;provider:number;value:NonNullable<CalculationForSave>}|undefined;
  let saveEpoch=0;
  const publish = (result: Result,direction: string) => {
    publication = {direction,result};
    publications.append(validationGeneration,direction,result);
    verified = undefined;
    pendingCalculation = saveCandidate = receipt = undefined;
  };
  const approvalKey = randomBytes(32);
  const approvalProof = (command: SpreadsheetEdit) => createHmac('sha256',approvalKey)
    .update(String(validationGeneration)).update(':').update(validationFingerprint(command)).digest('base64url');
  let encryptedSource = options.encryptedSource === true;
  const sessionId = `xlsx:${nextDocumentGuid()}`;
  // The renderer sends a salted first digest on a transient read. Neither it
  // nor a password may be included in an edit, history or the XLSX package.
  const protectionTicket=(sheetId:string|null,verifier:object)=>createHmac('sha256',approvalKey)
    .update(JSON.stringify(['unlock-v1',sessionId,validationGeneration,sheetId,verifier])).digest('base64url');
  const authorizeUnlock=(ast: SpreadsheetSnapshot,input: SingleEdit)=>{
    const unlockTicket='unlockTicket' in input?input.unlockTicket:undefined;
    if(typeof unlockTicket!=='string')return false;
    if(input.kind==='workbook.setSecurity'){
      const verifier=ast.workbook.security.protection?.workbookVerifier;
      return !!verifier && unlockTicket===protectionTicket(null,verifier);
    }
    if(input.kind!=='sheet.setProtection'||typeof input.sheetId!=='string')return false;
    const verifier=ast.worksheets.get(input.sheetId)?.protection?.verifier;
    return !!verifier && unlockTicket===protectionTicket(input.sheetId,verifier);
  };
  const cellLocator=(sheetId: string,cell: string)=>createHmac('sha256',approvalKey)
    .update(JSON.stringify(['cell-v1',sessionId,validationGeneration,sheetId,cell])).digest('base64url');
  const sourceDigest = originalBytes && createHash('sha256').update(originalBytes).digest('hex');
  const withPreview = (ast: SpreadsheetSnapshot) => {
    if (!ast.preview.deferred) return ast;
    throw Object.assign(new Error('XLSX preview was disabled for this session. Use readWorkbookPage or an AST query.'),
      {code:'XLSX_PREVIEW_DISABLED'});
  };

  let recentCell: import('./spreadsheet/calculationTypes.js').CalculationOptions['recentCell'];
  let rtd: ReturnType<typeof readXlsxRtdFeed>|undefined;
  let rtdConnection: string|undefined;
  let rtdProjection: {source:SpreadsheetSnapshot;ast:SpreadsheetSnapshot}|undefined;
  const feedEnvironment = (reader?: ReturnType<typeof readXlsxRtdFeed>) => omitUndefined({ documentPath: filePath, ...options.formulaEnvironment, rtd: reader });
  const calculateFeed = (ast: SpreadsheetSnapshot, reader: ReturnType<typeof readXlsxRtdFeed>) => recalculateXlsxAst(ast, { references: xlsxRtdReferences(ast), providerRefresh: true },
    { ...options, formulaEnvironment: feedEnvironment(reader) });
  const liveWorkbook = () => {
    if (missing || !rtd || book.current.workbook.calculation?.mode === 'manual') return book.current;
    if (rtdProjection?.source !== book.current) {
      const { ast: live } = calculateFeed(book.current, rtd);
      rtdProjection = { source: book.current, ast: live === book.current ? { ...live } : live };
    }
    return rtdProjection.ast;
  };
  const snapshot = () => Object.freeze({ ast: book.current, sourceEntries, recentCell, handles });
  const updateHistorySnapshot = () => {
    const prior=history[cursor-1],next=history[cursor];
    if(prior)history[cursor-1]=Object.freeze({...prior,after:snapshot()});
    if(next)history[cursor]=Object.freeze({...next,before:snapshot()});
  };
  // Read through a private source AST draft. Discard it after projecting;
  // never compile the workbook as a side effect of a query.
  const withSourceView = <T>(project: (entries: Map<string, Uint8Array>) => T, ast = book.current): T =>
    projectXlsxSourceParts(ast.source.xmlParts, sourceEntries, draft => {
      bindXlsxDomainEdits(draft,ast,{...options});
      return project(draft);
    });
  // Keep at most one derived layout. Never replace the session AST, enable
  // the interactive preview or attach the layout to undo/redo snapshots.
  let printCache:{source:SpreadsheetSnapshot;view:SpreadsheetSnapshot}|undefined;
  const printWorkbook = (ast: SpreadsheetSnapshot & Parameters<typeof projectDeferredPrint>[2]) => {
    if (!ast.preview.deferred) return ast;
    if (printCache?.source === ast) return printCache.view;
    const preview = withSourceView(draft => projectDeferredPrint(filePath, draft, ast, xlsxPreviewSource(draft)), ast);
    return {...ast,preview};
  };
  const materializedEntries = () => preserveCompatibility(materializeXlsxWorkbookAst(book.current, sourceEntries, options));
  const restore = (value: EditState) => {
    book.current = value.ast;
    sourceEntries = value.sourceEntries;
    recentCell = value.recentCell;
    switchHandles(value.handles ?? new Map<string, { sheetId: string; cell: string; }>());
    pending = undefined;
  };
  const state = () => Object.freeze({
    id: sessionId,
    filePath,
    format: 'xlsx',
    sourceHash: sourceDigest,
    revision: historyOffset + cursor,
    generation: validationGeneration,
    dirty: cursor !== cleanCursor,
    canUndo: cursor > 0,
    canRedo: cursor < history.length,
  });
  const serializableAst = () => cursor === cleanCursor || book.current.source.signatureParts.length
    ? book.current : reserveXlsxWorkbookSheetIds(book.current, issuedSheetIdCeiling);
  // Serialization, encrypted serialization and the explicit compiler all run
  // the same plan check. Only the caller responsible for writing confirms it.
  const serializePackage = (context?: Pick<EncryptionOptions,'signal'|'purpose'>) => compileSnapshot({...optionalField('saveSignal', context?.signal)},false,context?.purpose==='save').bytes;
  // A retry of one unchanged draft may reuse its private calculation. An
  // observation or a failed compiler cannot publish that result to the AST.
  function calculationForOutput(ast: SpreadsheetSnapshot,signal?: AbortSignal) {
    signal?.throwIfAborted();
    const previous=pendingCalculation;
    const context=readContext();
    if (previous && previous.root===book.current && previous.generation===validationGeneration &&
        previous.environment===environmentRevision && previous.epoch===evaluationEpoch &&
        previous.context===context && previous.provider===providerRevision)
      return previous.value;
    const value=calculateBeforeSave(ast,signal);
    pendingCalculation=value && {root:book.current,generation:validationGeneration,
      environment:environmentRevision,epoch:evaluationEpoch,context,provider:providerRevision,value};
    return value;
  }
  // Reuse the explicit command's binding, diagnostics and completion rules.
  // Only the output being persisted sees this candidate until acknowledgement.
  function calculateBeforeSave(ast: SpreadsheetSnapshot,signal=options.signal) {
    const settings=ast.workbook.calculation;
    if (settings?.mode!=='manual' || !settings.calculateOnSave ||
        settings.calculationCompleted!==false || ast.source.signatureParts.length) return;
    const calculation=createCalculationRecord();
    const {working,result}=applyXlsxTransaction({...snapshot(),ast},{kind:'workbook.recalculate'},{
      filePath,options:omitUndefined({...options,signal,cellLocator,traceCalculation:calculation.record}),validationGeneration,
      calculateFeed,allocateObjectIdentity:xlsxObjectIdentityAllocation().allocate,planValidation:true});
    signal?.throwIfAborted();
    return {working,result,calculation};
  }
  function adoptSavedCalculation(candidate: CalculationForSave) {
    if (!candidate) return;
    const {working,result,calculation}=candidate;
    if (result.changed) {
      book.current=working.ast;
      sourceEntries=working.sourceEntries;
      for (const path of result.changedParts) retainedParts.add(path);
      validationGeneration++;
      publish(result,'derived');
      updateHistorySnapshot();
    }
    if (calculation.ran) verified=calculation.finish(validationGeneration,++evaluationEpoch);
  }
  const checkRevision = (expected?: {id?:string;generation?:number;environmentRevision?:number}) => {
    if (!active) throw Object.assign(new Error('XLSX document session is closed'),{code:'XLSX_CLOSED'});
    options.signal?.throwIfAborted();
    if (expected && (expected.id !== sessionId || expected.generation !== validationGeneration ||
        expected.environmentRevision !== undefined && expected.environmentRevision !== environmentRevision)) {
      throw Object.assign(new Error('工作簿版本已更改，请重新读取'),{code:'XLSX_STALE_REVISION',currentGeneration:validationGeneration,retryable:true});
    }
  };
  const markClean = () => {
    saveEpoch++;
    pendingCalculation = saveCandidate = receipt = undefined;
    pending = undefined;
    const ast = serializableAst();
    if (ast !== book.current) {
      // A published sheet id remains retired after undo, even when no
      // undoable entry owns this monotone change to workbook.xml.
      retainedParts.add(ast.source.workbookPart);
      book.current = ast;
      updateHistorySnapshot();
    }
    cleanCursor = cursor;
  };
  const acceptSaved = (expected: unknown) => {
    if(!recordInput(expected)) throw Object.assign(new Error('Missing or expired XLSX output receipt'),{code:'XLSX_STALE_REVISION'});
    checkRevision(expected);
    const issued=saveCandidate?.token===expected?.token ? saveCandidate : receipt;
    if (!expected || expected.receiptVersion!==1 || !issued || issued.generation !== validationGeneration ||
        expected.filePath !== filePath || expected.outputHash !== issued.outputHash ||
        expected.token !== issued.token) {
      throw Object.assign(new Error('Missing or expired XLSX output receipt'),{code:'XLSX_STALE_REVISION'});
    }
    savedParts = issued.parts;
    adoptSavedCalculation(issued.calculated);
    savedGeneration = validationGeneration;
    markClean();
  };
  function replaceableInteraction(command: Pick<SpreadsheetEdit,'xlsxInteraction'>) {
    const interaction = command.xlsxInteraction;
    if (interaction?.replace !== true) return;
    const previous = history[cursor - 1];
    if (!previous || cursor !== history.length || cursor === cleanCursor || typeof interaction.id !== 'string'
        || previous.command.xlsxInteraction?.id !== interaction.id) {
      throw new Error('工作簿已更改，请重新填充或粘贴。');
    }
    return previous;
  }
  const mutate = (command: SpreadsheetEdit, { derived = false, savedSheetIdCeiling = 0, savedObjectSeed, replaying = false, planOnly = false, candidate, actor = 'local', approved = false, signal }: { derived?: boolean; savedSheetIdCeiling?: number; savedObjectSeed?: string; replaying?: boolean; planOnly?: boolean; candidate?: Pending; actor?: string; approved?: boolean; signal?: AbortSignal } = {}) => {
    checkRevision();
    const operationSignal = signal && options.signal ? AbortSignal.any([signal,options.signal]) : signal ?? options.signal;
    operationSignal?.throwIfAborted();
    if (!command || typeof command.kind !== 'string') throw new TypeError('Invalid XLSX command');
    if(!replaying&&!planOnly) restoringHistory=false;
    const generation = validationGeneration;
    if (command.kind !== 'document.removeDigitalSignatures' && book.current.source.signatureParts.length > 0) {
      throw Object.assign(new Error('This OOXML package is digitally signed and is read-only until its signatures are explicitly removed'),{code:'XLSX_SIGNED'});
    }
    const commandBytes = derived ? 0 : encodeCommand(command).byteLength;
    const replacement = derived || replaying ? undefined : replaceableInteraction(command);
    const before = replacement?.before ?? snapshot();
    const approval = command.validationApproval;
    if (!replaying && approval !== undefined && approval?.proof !== approvalProof(command)) {
      throw new Error('The spreadsheet changed before the data validation warning was accepted');
    }
    if (replaying && approval?.command === validationFingerprint(command)) {
      command = { ...command,validationApproval:{...approval,generation:validationGeneration} };
    }
    const historyBefore = derived ? [...history] : undefined;
    // Undo restores workbook content, while identities already exposed by the session stay reserved.
    const ceiling = Math.max(issuedSheetIdCeiling, savedSheetIdCeiling);
    const baseAst = reserveXlsxWorkbookSheetIds(before.ast, ceiling);
    const objectIdentities = candidate?.objectIdentities ?? xlsxObjectIdentityAllocation(savedObjectSeed);
    const calculation=candidate?.calculation ?? createCalculationRecord();
    const transaction = candidate?.transaction ?? applyXlsxTransaction({
      ...before, ast: baseAst,
    }, command, { filePath, options:omitUndefined({...options,signal:operationSignal,cellLocator,authorizeUnlock,traceCalculation:calculation.record}), validationGeneration, calculateFeed, allocateObjectIdentity: objectIdentities.allocate,
      replaying, planValidation:planOnly });
    operationSignal?.throwIfAborted();
    checkRevision({id:sessionId,generation});
    const { working, result: change, validationIssues } = transaction;
    if (planOnly) {
      const token = randomBytes(24).toString('base64url');
      if (validationIssues.some(item=>'code' in item && item.code==='XLSX_MERGE_CONFIRMATION')) {
        const confirmed=(action:SingleEdit):SingleEdit=>action.kind==='sheet.mergeCells'?{...action,discardCoveredContent:true}:action;
        command=command.kind==='document.batch'?{...command,commands:command.commands.map(confirmed)}:confirmed(command);
      }
      pending = { token, command, generation, objectIdentities, transaction, actor, calculation };
      observationConflict=undefined;
      return Object.freeze({token,generation,revision:historyOffset+cursor,
        status:validationIssues.some(item=>item.severity==='stop') ? 'blocked' : validationIssues.length ? 'confirmation' : change.changed ? 'ready':'unchanged',
        summary:summarizeXlsxChange(change),
        issues:structuredClone(validationIssues.slice(0,32)),issueCount:validationIssues.length,
        blocked:validationIssues.some(issue=>issue.severity === 'stop')});
    }
    if (candidate) {
      const stop = validationIssues.find(issue=>issue.severity==='stop');
      const issue=stop??validationIssues[0];
      if (issue && (stop || !approved)) {
        throw Object.assign(new Error('XLSX data validation requires review'),{code:'code' in issue?issue.code:'XLSX_VALIDATION',cell:issue.cell});
      }
      for (const nested of command.kind === 'document.batch' ? command.commands : [command]) {
        if (options.authorize && !options.authorize(nested.kind)) throw Object.assign(new Error('XLSX action is not authorized'),{code:'XLSX_FORBIDDEN'});
      }
      checkRevision({id:sessionId,generation:candidate.generation});
    }
    pending = undefined;
    if (!change.changed) {
      if(calculation.ran)verified=calculation.finish(validationGeneration,++evaluationEpoch);
      if (replacement) {
        restore(before);
        validationGeneration += 1;
        publish(replacement.result,'undo');
        cursor -= 1;
        discardRedo();
        return Object.freeze({ changed:true, changedParts:replacement.result.changedParts,
          status:'success',generation:validationGeneration,revision:historyOffset+cursor,replacedLast:true,removedLast:true });
      }
      return Object.freeze({ changed: false, status:'unchanged',generation:validationGeneration,changedParts: Object.freeze([]), revision: historyOffset+cursor, summary:summarizeXlsxChange(change),
        ...(derived ? { rollback: () => undefined } : {}) });
    }
    const charge = !derived ? historyCharge(command,change) : undefined;
    book.current = working.ast;
    issuedSheetIdCeiling = Math.max(ceiling, xlsxWorkbookSheetIdCeiling(book.current));
    validationGeneration += 1;
    sourceEntries = working.sourceEntries;
    recentCell = working.recentCell;
    switchHandles(working.handles ?? handles,command);
    const result = baseAst === before.ast ? change : Object.freeze({
      ...change,
      changedParts: Object.freeze([...new Set([...change.changedParts, baseAst.source.workbookPart])].sort()),
    });
    publish(result, derived ? 'derived' : 'apply');
    if(calculation.ran)verified=calculation.finish(validationGeneration,++evaluationEpoch);
    if (charge && !derived) {
      let stored = command;
      if (replacement) {
        if(!command.xlsxInteraction) throw new Error('Missing XLSX replacement identity');
        stored = {...command,xlsxInteraction:{id:command.xlsxInteraction.id}};
        if (approval) stored = {...stored,validationApproval:{...approval,command:validationFingerprint(stored)}};
        releaseHistory(replacement);
        history[cursor - 1] = Object.freeze({ before,after:snapshot(),command:stored,result,charge,bytes:commandBytes });
      } else {
        if (cleanCursor > cursor) cleanCursor = -1;
        discardRedo();
        history.push(Object.freeze({ before, after: snapshot(), command, result, charge, bytes:commandBytes }));
        cursor += 1;
      }
      historyBytes += commandBytes;
      budget.update(charge,1);
      while (history.length > historyLimit || historyBytes > byteLimit || budget.exceeded()) {
        const expired = history.shift();
        if (!expired) break;
        releaseHistory(expired);
        for (const part of expired.result.changedParts) retainedParts.add(part);
        cursor--;
        historyOffset++;
        if (cleanCursor >= 0) cleanCursor--;
      }
      const summary = summarizeXlsxChange(result);
      record(command.kind,replaying ? 'replay' : actor,summary,approved || !!approval);
      // Persist the inputs needed to reproduce identities without replaying abandoned edits.
      const objectSeed = objectIdentities.usedSeed();
      const replayCommand = baseAst !== before.ast || objectSeed
        ? { kind: replayWithIdentities, command:stored, ceiling, ...(objectSeed ? { objectSeed } : {}) } : replacement ? stored : undefined;
      return exposeXlsxChange({ ...result, summary, revision: historyOffset+cursor,generation:validationGeneration,
        status:book.current.workbook.calculation?.calculationCompleted===false ? 'calculation-pending':'success',
        ...(replacement ? {replacedLast:true} : {}),
        ...(replayCommand ? { replayCommand } : {}) });
    }
    updateHistorySnapshot();
    const pin = validationGeneration, epoch=saveEpoch;
    let active = true;
    return Object.freeze({
      ...result,
      revision: cursor,
      rollback() {
        if (!active) return;
        active = false;
        if (!active || pin !== validationGeneration || epoch !== saveEpoch) return;
        restore(before);
        validationGeneration += 1;
        publish(result,'rollback');
        if(historyBefore)history=historyBefore;
      },
    });
  };

  function bindOutput(bytes: Uint8Array,parts: PartHashes,ordinary=false,calculated: CalculationForSave) {
    const outputHash=createHash('sha256').update(bytes).digest('hex');
    const token=createHmac('sha256',approvalKey).update(JSON.stringify([filePath,sessionId,saveEpoch,validationGeneration,outputHash])).digest('base64url');
    receipt={generation:validationGeneration,outputHash,token,parts,calculated};
    if (ordinary) saveCandidate=receipt;
    return Object.freeze({...state(),receiptVersion:1,outputHash,token});
  }

  function changedPaths(){
    const planned = new Set(retainedParts);
    for (let i=0; i<cursor; i++) for (const part of history[i]?.result.changedParts??[]) planned.add(part);
    return planned;
  }
  function preflightSave(rewrite=false){
    checkRevision();
    const unchanged=originalBytes && book.current===originalAst && sourceEntries===originalEntries;
    if (rewrite || !unchanged) requireArrayFormulas(book.current);
    checkWorkbookSave(book.current,unchanged?new Set<string>():changedPaths(),rewrite);
  }

  function compileSnapshot({mode='incremental',strict=true,relocation,inspectCompatibility=false,saveSignal}: { mode?: 'full' | 'incremental'; strict?: boolean; relocation?: SpreadsheetSnapshot['relocation']; inspectCompatibility?: boolean; saveSignal?: AbortSignal }={},detached=false,ordinary=false) {
      const signal=saveSignal && options.signal ? AbortSignal.any([options.signal,saveSignal]) : saveSignal ?? options.signal;
      signal?.throwIfAborted();
      checkRevision();
      if (!['incremental','full'].includes(mode)) throw new TypeError('Invalid XLSX compilation mode');
      preflightSave(mode==='full'||!!relocation?.length);
      const planned=changedPaths();
      let ast = serializableAst();
      let inputs=sourceEntries;
      if (ast !== book.current) planned.add(ast.source.workbookPart);
      const calculated=ordinary && cursor!==cleanCursor ? calculationForOutput(ast,signal) : undefined;
      if (calculated) {
        ast=calculated.working.ast;
        inputs=calculated.working.sourceEntries;
        for (const path of calculated.result.changedParts) planned.add(path);
      }
      if (relocation?.length) {
        if (!detached) throw new Error('另存链接需要独立的工作簿快照');
        ast=Object.freeze({...ast,relocation});
        for (const link of relocation) planned.add(link.part);
      }
      if(calculated||relocation?.length)checkWorkbookSave(ast,planned);
      const compatibility=inspectCompatibility ? compatibilitySummary(ast,signal) : undefined;
      let report: ReturnType<typeof xlsxCompileReport>|undefined;
      const inspect = (output: ReadonlyMap<string, Uint8Array>) => {
        report = xlsxCompileReport(originalEntries,output,planned,mode);
        if(!originalAst)throw new Error('XLSX document session is closed');
        checkOpaqueValues(originalAst, originalEntries, output, report.changed);
        if (strict && mode === 'incremental' && report.unplanned.length)
          throw Object.assign(new Error('Unexpected XLSX part changes · '+report.unplanned.join(', ')),
            {code:'XLSX_UNPLANNED_PART',parts:report.unplanned});
      };
      const finish = (bytes: Uint8Array) => {
        if (!report) throw new Error('XLSX compilation report is unavailable');
        const parts=new Map<string,string|true>();
        for(const part of report.parts)if(part.after)parts.set(part.path,part.after);
        const baseline=savedParts;
        const sinceSaved = baseline ? [...new Set([...baseline.keys(),...parts.keys()])]
          .filter(path=>parts.get(path)!==baseline.get(path)).sort() : report.changed;
        const auditReport=Object.freeze({...report,baseline:'opened',savedGeneration,
          changedSinceSaved:Object.freeze(sinceSaved)});
        const finalReport=compatibility?Object.freeze({...auditReport,compatibility}):auditReport;
        return detached ? {bytes,report:finalReport} : {bytes,report:finalReport,revision:bindOutput(bytes,parts,ordinary,calculated)};
      };
      if (originalBytes && mode === 'incremental' && ast === originalAst && sourceEntries === originalEntries) {
        inspect(originalEntries);
        return finish(Buffer.from(originalBytes));
      }
      if (planned.size) {
        const projected = withoutExcelRevisionPointer(ast);
        if(projected!==ast)planned.add(ast.source.workbookPart);
        ast=projected;
      }
      const bytes = compileXlsxArchive(ast,inputs,{...options,signal},{mode,preserveCompatibility,inspect});
      signal?.throwIfAborted();
      return finish(bytes);
    }

  function compressedCopy(request: WorkbookRequest) {
    if (encryptedSource || book.current.source.signatureParts.length)
      throw new Error('加密或签名的文件不能直接压缩导出');
    if (!/\.xlsx$/iu.test(filePath)) throw new Error('请先另存为 XLSX 文件');
    const {bytes}=compileSnapshot({},true);
    const expected={id:sessionId,generation:validationGeneration};
    const originalSize=bytes.length;
    const resources=new Map<string,number>();
    const pictures: { sheetId: string; drawingId: string; name: string; media: string; size: number; }[]=[];
    for(const sheet of book.current.worksheets.values()){
      if(sheet.opaqueSource)continue;
      const items=removableObjects(book.current,{sheetId:sheet.id,ranges:['A1:XFD1048576'],floatingOnly:true});
      for(const item of items){
        if(item.category!=='picture'||item.protected||!item.media||!item.mime||!['image/png','image/jpeg'].includes(item.mime))continue;
        const size=sourceEntries.get(item.media)?.length;
        if(!size)continue;
        resources.set(item.media,size);
        pictures.push({sheetId:sheet.id,drawingId:item.id,name:item.name,media:item.media,size});
      }
    }
    const details={expected,originalSize,mediaBytes:[...resources.values()].reduce((a,b)=>a+b,0),
      filename:(filePath.split(/[\\/]/u).pop()??filePath).replace(/\.xlsx$/iu,'（已压缩）.xlsx')};
    if(request.inspect===true)return {...details,pictures};
    let output=bytes;
    const replacements=request.replacements??[];
    if(!isList(replacements)||replacements.length>pictures.length)throw new Error('压缩图片列表无效');
    if(replacements.length){
      checkRevision(request.expected);
      if(!request.expected)throw new Error('请先预览可压缩图片');
      const allowed=new Map(pictures.map(item=>[item.drawingId,item]));
      const commands=replacements.map(replacement=>{
        if(!recordInput(replacement))throw new Error('无效的压缩图片');
        const {drawingId,sheetId,mimeType,dataBase64}=replacement;
        if(typeof drawingId!=='string'||typeof sheetId!=='string'||typeof mimeType!=='string')
          throw new Error('无效的压缩图片');
        const item=allowed.get(drawingId);
        if(!item||item.sheetId!==sheetId||!allowed.delete(drawingId)||!['image/png','image/jpeg'].includes(mimeType)||
          typeof dataBase64!=='string'||Buffer.byteLength(dataBase64,'base64')>=item.size)
          throw new Error('无效的压缩图片');
        return {kind:'sheet.replaceDrawingImage' as const,sheetId,drawingId,mimeType,dataBase64};
      });
      const plan=applyXlsxTransaction(snapshot(),{kind:'document.batch',commands},{
        filePath,options:{...options,cellLocator},validationGeneration,calculateFeed,
        allocateObjectIdentity:xlsxObjectIdentityAllocation().allocate,planValidation:true});
      if(plan.validationIssues.length)throw new Error('压缩图片未通过校验');
      const copy=reserveXlsxWorkbookSheetIds(plan.working.ast,issuedSheetIdCeiling);
      output=compileXlsxArchive(withoutExcelRevisionPointer(copy),plan.working.sourceEntries,options,{mode:'incremental',preserveCompatibility});
    }
    const best = recompressXlsxArchive(output, data =>
      openXlsxPackage(data,options.archiveLimits,options.signal).entries);
    const smaller=best.length<originalSize;
    return {...details,compressedSize:Math.min(originalSize,best.length),changed:smaller?replacements.length:0,
      ...(request.export===true&&smaller?{base64:Buffer.from(best).toString('base64')}:{})};
  }

  function semanticSummary(ast: SpreadsheetSnapshot,request: WorkbookRequest) {
    if(typeof request.sheet!=='string')throw new Error('Worksheet unavailable');
    const sheet=ast.worksheets.get(request.sheet);
    if (!sheet || sheet.opaqueSource) throw new Error('Worksheet unavailable');
    const areas=selectionRanges(request.ranges);
    const start=Math.min(...areas.map(r=>r.start.row));
    const end=Math.max(...areas.map(r=>r.end.row));
    const first=request.nextRow ?? start;
    if (typeof first!=='number'||!Number.isSafeInteger(first)||first<start||first>end) throw new RangeError('Invalid selection cursor');
    const rows: Array<{index:number; cells:{column:number;row:number;occupied:boolean;rawValue:ReturnType<typeof scalarValue>;formula?:string;calculationIssue?:ReturnType<typeof calculationStatus>['calculationIssue']}[]}>=[];
    let scanned=0,nextRow: number | undefined;
    const visible=request.visibleOnly===true;
    const shown=(c: {column:number})=>{
      const layout=sheet.layout?.columns?.get(c.column);
      return !layout?.hidden && layout?.width!==0;
    };
    let at=summaryCellOffset(sheet.cells,{row:first,column:1});
    for(let i=summaryOffset(sheet.rows,first);i<sheet.rows.length;i++){
      const row=sheet.rows[i];
      if(!row||row.index>end) break;
      const cells: Array<import('./spreadsheet/spreadsheetTypes.js').ToolCell>=[];
      for(let cell=sheet.cells[at];cell?.row===row.index;cell=sheet.cells[++at])cells.push(cell);
      if(request.windowed && (rows.length>=(typeof request.windowRows==='number'?request.windowRows:2048)||scanned+cells.length>16384)) {nextRow=row.index;break;}
      scanned+=cells.length;
      if (visible && (row.hidden || row.height===0)) continue;
      rows.push({index:row.index,cells:(visible?cells.filter(shown):cells).map(c=>omitUndefined({
        column:c.column,row:c.row,occupied:!!c.missingArray||!!c.formula||!!c.content,
        rawValue:scalarValue(c,ast.sharedStrings),formula:c.formula?.text,
        calculationIssue:calculationStatus(ast,sheet,c,options.formulaEnvironment).calculationIssue,
      }))});
    }
    const manual=manualCalculationPending(ast,ast.workbook.calculation,sheet.id);
    return {...summarizeXlsxSelection(rows,request,manual),scanned,nextRow};
  }
  const session = {
    state,
    assertEditable:()=>requireArrayFormulas(book.current),
    checkWorkbookSave:()=>preflightSave(),
    async reviewWorkbook(request: ReviewContext) {
      checkRevision();
      const {signal}=request;
      signal?.throwIfAborted();
      const ast=book.current,generation=validationGeneration,epoch=evaluationEpoch,context=readContext();
      const env=environmentRevision,provider=providerRevision;
      const key=request.stage==='calculate'&&request.viewId
        ? JSON.stringify([request.stage,request.viewId??'']) : undefined;
      const ticket=Symbol();
      if(key){
        reviewWindows.delete(key);
        if(reviewWindows.size>=32){
          const oldest=reviewWindows.keys().next();
          if(!oldest.done)reviewWindows.delete(oldest.value);
        }
        reviewWindows.set(key,ticket);
      }
      const valid=()=>(!key||reviewWindows.get(key)===ticket) &&
        ast===book.current && generation===validationGeneration && epoch===evaluationEpoch &&
        env===environmentRevision && context===readContext() && provider===providerRevision;
      // Yield before binding an expensive target calculation. A cancelled
      // window must never promote its result into the official cache.
      await new Promise(resolve=>setImmediate(resolve));
      signal?.throwIfAborted();
      checkRevision({id:sessionId,generation,environmentRevision:env});
      const result=reviewWorkbook(ast,request,{generation,epoch,environmentRevision:env,providerRevision:provider,
        device:!!options.layoutMetrics,...optionalField('locale', options.formulaEnvironment?.locale),
        changed:ast===originalAst?new Set<string>():changedPaths()});
      signal?.throwIfAborted();
      if(!valid())throw Object.assign(new Error('工作簿或计算环境已变更。'),{code:'DOCUMENT_STALE_REVIEW'});
      return result;
    },
    visibleWorksheetCount: () => book.current.workbook.sheets.filter((sheet) =>
      sheet.kind === 'worksheet' && !['hidden','veryHidden'].includes(sheet.state)).length,
    ast: () => exposeXlsxSnapshot(active),
    capabilities() {
      return { ...xlsxProtocol, commands:xlsxCommands };
    },
    observeCell(sheetId: string,cell: string) {
      checkRevision();
      const address = Object.freeze({sheetId,cell});
      if (!lookupCell(book.current,address)) throw Object.assign(new Error('Missing XLSX cell'),{code:'XLSX_MISSING_CELL'});
      for (const [id,prior] of handles) if (sheetId === prior.sheetId && cell === prior.cell) return id;
      if (handles.size >= 4096) throw new RangeError('XLSX observed cell limit exceeded');
      const handle = nextDocumentGuid();
      if (pending) {
        const plan=pending.transaction;
        if (plan.handleSteps>1 || pending.command.xlsxInteraction?.replace) {
          // A batch may delete a cell and then create another one at its address.
          observationConflict=pending.token;
          pending=undefined;
        } else {
          const observed=new Map([[handle,address]]);
          const next=plan.handleStep ? advanceHandles(observed,plan.handleStep,plan.working.ast) : observed;
          plan.working={...plan.working,handles:new Map([...plan.working.handles??[],...next])};
        }
      }
      handles = new Map(handles).set(handle,address);
      updateHistorySnapshot();
      return handle;
    },
    resolveCell(handle: string,{explain=false}={}) {
      checkRevision();
      const address = handles.get(handle);
      if (!address && explain) return { expired:true, ...(
        expiredHandles.get(handle) ?? {reason:'unknown-or-expired',generation:validationGeneration}) };
      return address && { ...address,generation:validationGeneration };
    },
    prepare(command: DocumentFields, expected?: Revision, signal?: AbortSignal) {
      checkRevision(expected);
      return mutate(readEdit(structuredClone(command),options.authorize), {planOnly:true,...optionalField('signal', signal)});
    },
    cancel(token: string) {
      if (!pending || token !== pending.token) return false;
      pending = undefined;
      return true;
    },
    commit(token: string, {approved=false}={}) {
      checkRevision();
      if (token && token===observationConflict) throw Object.assign(new Error('新的跟踪单元格需要重新预演批量操作'),{
        code:'XLSX_STALE_PLAN',cause:'observation-registered',retryable:true});
      if (!pending || token !== pending.token || pending.generation !== validationGeneration)
        throw Object.assign(new Error('XLSX edit plan has expired'),{code:'XLSX_STALE_PLAN',retryable:true});
      return mutate(pending.command,{candidate:pending,approved:approved === true,actor:pending.actor});
    },
    layoutDiagnostics() {
      return structuredClone(options.layoutMetrics?.substitutions?.() ?? []);
    },
    historyInfo({breakdown=false}={}) {
      return Object.freeze({...(breakdown && budget.inspect()),bytes:historyBytes,byteLimit,historyLimit,undo:cursor,redo:history.length-cursor,discarded:historyOffset});
    },
    auditTrail() {
      return audit.slice();
    },
    changes({generation,offset=0,limit=32,section='nodes'}: { generation?: number; offset?: number; limit?: number; section?: string }={}) {
      checkRevision({id:sessionId,...optionalField('generation', generation)});
      if (!Number.isSafeInteger(offset) || offset<0 || !Number.isSafeInteger(limit) || limit<1 || limit>100)
        throw new RangeError('Invalid XLSX changes page');
      if (!['nodes','references','parts','imports','structural'].includes(section)) throw new RangeError('Invalid XLSX change section');
      const result=publication.result;
      const items=(section==='nodes'?result.changedNodeIds:section==='parts'?result.changedParts:
        section==='references'?result.referenceChanges:section==='imports'?result.imports:result.structuralChanges)??[];
      const page=structuredClone(items.slice(offset,offset+limit));
      if(section==='references' && ['undo','rollback'].includes(publication.direction)) {
        for(const item of page)if(item && typeof item==='object'){
          const before='before' in item?item.before:undefined,after='after' in item?item.after:undefined;
          Object.assign(item,{before:after,after:before});
        }
      }
      return {generation,direction:publication.direction,section,offset,total:items.length,items:page,
        ...(offset+limit<items.length && {nextOffset:offset+limit})};
    },
    apply(command: DocumentFields, expected?: Revision & {signal?:AbortSignal}, signal?: AbortSignal) {
      signal??=expected?.signal;
      if(expected?.signal && expected.id===undefined && expected.generation===undefined)checkRevision();
      else checkRevision(expected);
      const input = readEdit(structuredClone(command),options.authorize);
      if (pending && input.validationApproval?.plan===pending.token &&
          validationFingerprint(input)===validationFingerprint(pending.command) &&
          input.revisionIdentity===undefined && pending.command.revisionIdentity===undefined) {
        return mutate(input,{candidate:pending,approved:true,...optionalField('signal', signal)});
      }
      if (input.validationApproval?.plan && input.revisionIdentity===undefined)
        throw Object.assign(new Error('The spreadsheet changed before the data validation warning was accepted'),{code:'XLSX_STALE_PLAN'});
      return mutate(input,{...optionalField('signal', signal)});
    },
    replay(input: DocumentFields) {
      const command = structuredClone(input);
      if (command.kind !== replayWithIdentities) return mutate(readEdit(command,options.authorize),{replaying:true});
      if (typeof command.ceiling!=='number'||!Number.isInteger(command.ceiling) || command.ceiling < 0 || command.ceiling > maximumXlsxSheetId
          || !recordInput(command.command) || typeof command.command.kind !== 'string'
          || command.objectSeed !== undefined && !validXlsxObjectSeed(command.objectSeed)) {
        throw new Error('XLSX identity history is invalid');
      }
      return mutate(readEdit(command.command,options.authorize), { savedSheetIdCeiling: command.ceiling, ...optionalField('savedObjectSeed', command.objectSeed),replaying:true });
    },
    applyDerived: (command: DocumentFields) => mutate(readEdit(structuredClone(command),options.authorize), { derived: true }),
    undo() {
      const item=history[cursor-1];
      if (!item) return false;
      restore(item.before);
      cursor -= 1;
      validationGeneration += 1;
      publish(item.result,'undo');
      record('undo','local',summarizeXlsxChange(item.result));
      return true;
    },
    redo() {
      const item=history[cursor];
      if(!item)return false;
      restore(item.after);
      cursor += 1;
      validationGeneration += 1;
      publish(item.result,'redo');
      record('redo','local',summarizeXlsxChange(item.result));
      return true;
    },
    compile(request: {mode?:'full'|'incremental';strict?:boolean;inspectCompatibility?:boolean}={}) {
      if (!request || typeof request!=='object' || isList(request) ||
          Object.keys(request).some(key=>!['mode','strict','inspectCompatibility'].includes(key)))
        throw new TypeError('Invalid XLSX compilation options');
      if (encryptedSource) throw new Error('Use serializeEncrypted for encrypted workbooks');
      return compileSnapshot(request);
    },
    outputReceipt() {
      if (!receipt) return undefined;
      return {...state(),receiptVersion:1,token:receipt.token,outputHash:receipt.outputHash};
    },
    restoreCleanCursor(){
      checkRevision();
      if(!restoringHistory || saveEpoch>0)throw Object.assign(new Error('Cannot change the saved cursor after initialization'),{code:'XLSX_STALE_REVISION'});
      if (cursor>0) adoptSavedCalculation(calculateBeforeSave(serializableAst()));
      markClean();
    },
    encrypted() { return encryptedSource; },
    serializeForSave(password?: string,signal?: AbortSignal) {
      if (password !== undefined) return session.serializeEncrypted({password,purpose:'save',...optionalField('signal', signal)});
      if (encryptedSource) throw new Error('Encrypted workbooks require an output password');
      return serializePackage({purpose:'save',...optionalField('signal', signal)});
    },
    serialize() {
      checkRevision();
      if (encryptedSource) throw new Error('This session came from an encrypted source; use serializeEncrypted to avoid exposing plaintext');
      return serializePackage();
    },
    save() {
      if (encryptedSource) throw new Error('This session came from an encrypted source; use saveEncrypted to avoid silently writing plaintext');
      const output = serializePackage({purpose:'save'});
      acceptSaved(session.outputReceipt());
      return output;
    },
    serializeEncrypted(encryptionOptions: EncryptionOptions = {}) {
      const {purpose,signal,...encryption}=encryptionOptions;
      const previous=saveCandidate;
      const input=serializePackage({...optionalField('purpose', purpose),...optionalField('signal', signal)});
      if (!receipt)throw new Error('Missing XLSX output receipt');
      const {parts,calculated}=receipt;
      saveCandidate=previous;
      receipt=undefined;
      const output=encryptOfficeOpenXmlPackage(input, {
        ...encryption,
        cryptography: encryptionOptions.cryptography ?? options.cryptography ?? officeCryptography,
        entropy: encryptionOptions.entropy ?? options.entropy ?? officeEntropy,
      });
      signal?.throwIfAborted();
      bindOutput(output,parts,purpose==='save',calculated);
      return output;
    },
    saveEncrypted(encryptionOptions: EncryptionOptions = {}) {
      const output = session.serializeEncrypted({...encryptionOptions,purpose:'save'});
      acceptSaved(session.outputReceipt());
      encryptedSource = true;
      return output;
    },
    saveAs(targetPath: string) {
      if (extname(filePath).toLowerCase() !== extname(targetPath).toLowerCase()) throw new Error(`Cannot save XLSX session as ${targetPath}`);
      return session.save();
    },
    acceptSaved,
    preview(previewOptions: {resourceUrlBuilder?:Parameters<typeof projectXlsxWorkbookAst>[2]} = {}) {
      return projectXlsxWorkbookAst(withPreview(liveWorkbook()), filePath, previewOptions.resourceUrlBuilder);
    },
    exportDelimited(request: Parameters<typeof exportDelimited>[1] & {expected?:Revision;signal?:AbortSignal}) {
      checkRevision(request.expected);
      if (encryptedSource) throw new Error('Explicitly decrypt the workbook before exporting text');
      const revision=state();
      const output=exportDelimited(book.current,request);
      request.signal?.throwIfAborted();
      checkRevision(revision);
      return {...output,revision};
    },
    recoverRange(request: {expected?:Revision;sheetId:string;range:string}) {
      checkRevision(request.expected);
      if (encryptedSource) throw new Error('Explicitly decrypt the workbook before recovery');
      const output=readXlsxRangeSharing(book.current,{sheet:request.sheetId,range:request.range,action:'export'},createEmptyXlsxDocumentSession);
      const losses=[
        {kind:'selection-only',sheet:output.sheet,range:output.reference},
        {kind:'values-and-formats',detail:'Only values, supported formatting and column widths are copied. Formulas are not live.'},
        {kind:'excluded',detail:'Drawings, links, relationships, names, reviews, protections and unknown extensions are excluded.'},
        ...(book.current.parseDiagnostics??[]).map(({partPath,message})=>({kind:'unreadable',partPath,message})),
      ];
      if(!output.base64)throw new Error('Missing XLSX recovery data');
      return {name:'Recovered-'+output.name,bytes:Buffer.from(output.base64,'base64'),
        fidelity:'partial',losses,revision:state()};
    },
    readWorkbookPage(request: Parameters<typeof readXlsxWorkbookAstPage>[1] & {expected?:Parameters<typeof checkRevision>[0]}) {
      checkRevision(request.expected);
      return readXlsxWorkbookAstPage(liveWorkbook(), request);
    },
    async readWorkbookWindow(request: DocumentFields,signal?: AbortSignal) {
      if(!workbookRequest(request))throw new TypeError('Unsupported workbook window');
      const pin={id:sessionId,generation:validationGeneration,environmentRevision};
      signal?.throwIfAborted();
      checkRevision(request.expected);
      // A newer jump may cancel a request while it is waiting in the queue.
      // Only detached, read-only projections are eligible for this path.
      if (!['grid','selection-summary','drawing-hit','xlsx-agent-ast'].includes(request.view))
        throw new TypeError('Unsupported workbook window');
      const query=structuredClone(request);
      await new Promise(resolve=>setImmediate(resolve));
      signal?.throwIfAborted();
      checkRevision(pin);
      const page=session.readWorkbookView(query);
      signal?.throwIfAborted();
      checkRevision(pin);
      return page;
    },
    readWorkbookView(request: DocumentFields) {
      if(!workbookRequest(request))throw new TypeError('Invalid workbook request');
      checkRevision(request.expected);
      if (request.view === 'workbook-relocation') {
        preflightSave();
        const before=options.formulaEnvironment?.documentPath;
        if(!before||!originalAst) return;
        if(typeof request.destination!=='string'||!isList(request.history)||!request.history.every(recordInput))
          throw new TypeError('Invalid workbook relocation');
        const relocation=workbookRelocation(book.current,before,request.destination);
        const initial=workbookRelocation(originalAst,before,request.destination);
        const history=relocatedCommands(request.history,before,request.destination);
        if (!relocation.length && !initial.length && history===request.history) return;
        if (encryptedSource || book.current.source.signatureParts.length)
          throw new Error('带相对链接的加密或签名工作簿需要另存到原目录');
        const {bytes}=compileSnapshot({relocation},true,true);
        const baseline=initial.length ? compileXlsxArchive(Object.freeze({...originalAst,relocation:initial}),
          originalEntries,options,{mode:'incremental',preserveCompatibility}) : undefined;
        return {bytes,baseline,history};
      }
      if (request.view === 'workbook-calculation-trial') {
        const revision=validationGeneration;
        if(!isList(request.cells)||!request.cells.length||request.cells.length>1024)
          throw new RangeError('试算需指定 1 至 1024 个工作簿单元格');
        const cells=request.cells.map(item=>{
          if(!recordInput(item)||typeof item.sheetId!=='string'||typeof item.cell!=='string')throw new TypeError('工作簿试算地址无效');
          return {sheetId:item.sheetId,cell:item.cell};
        });
        const trial=calculateTrial(book.current,{target:documentTarget(request.target),cells},request.signal);
        checkRevision({id:sessionId,generation:revision});
        return {...trial,generation:revision};
      }
      if (request.view === 'sheet-compressed-copy') return compressedCopy(request);
      if (request.view === 'blank-rows') {
        if(typeof request.sheet!=='string'||typeof request.range!=='string')throw new TypeError('Invalid blank row selection');
        return {spans:blankRowPlan(book.current.worksheets.get(request.sheet),request.range),
          expected:{id:sessionId,generation:validationGeneration}};
      }
      if (request.view === 'sheet-picture-source') {
        const {sheetId,drawingId}=request;
        if(typeof sheetId!=='string'||typeof drawingId!=='string')throw new TypeError('Invalid picture source');
        const item=worksheetPicture(book.current,{sheetId,drawingId});
        const bytes=item.media&&sourceEntries.get(item.media);
        if (!bytes||xlsxImageIssue(bytes,item.mime)) throw new Error('图片资源不可用');
        return {id:item.id,name:item.name,mime:item.mime,base64:Buffer.from(bytes).toString('base64')};
      }
      if (request.view === 'sheet-removable-objects') {
        const {sheetId,ranges,floatingOnly}=request;
        if(typeof sheetId!=='string'||!isList(ranges)||!ranges.every(value=>typeof value==='string')
            ||floatingOnly!==undefined&&typeof floatingOnly!=='boolean')throw new TypeError('Invalid removable object selection');
        return {items:removableObjects(book.current,{sheetId,ranges:[...ranges],...optionalField('floatingOnly', floatingOnly)}),expected:{id:sessionId,generation:validationGeneration}};
      }
      if (request.view === 'sheet-organization') {
        const nextId = issuedSheetIdCeiling + 1;
        return {...worksheetOrganization(book.current, omitUndefined({destination:readOptionalText(request.destination),start:readOptionalText(request.start),back:readOptionalText(request.back)})),nextSheetId:'workbook:sheet:'+nextId,
          expected:{id:sessionId,generation:validationGeneration}};
      }
      if(request.view==='print')request.signal?.throwIfAborted();
      if(request.view==='grid' && book.current.preview.deferred) withPreview(book.current);
      if (request.view==='selection-summary' && (book.current.preview.deferred || request.windowed===true)) {
        if (request.windowRows!==undefined && (typeof request.windowRows!=='number'||!Number.isSafeInteger(request.windowRows) ||
          request.windowRows<1 || request.windowRows>2048 || request.windowed!==true))
          throw new RangeError('Selection window must contain between 1 and 2048 rows');
        request.signal?.throwIfAborted();
        if(request.nextRow!=null && !request.expected) throw new TypeError('Selection continuation requires a revision');
        const live=liveWorkbook();
        const page=live.preview.deferred ? semanticSummary(live,request) : readWorkbookView(live,request,options.layoutMetrics,
          live===book.current ? options.formulaEnvironment ?? {documentPath:filePath} : feedEnvironment(rtd));
        if(!recordInput(page))throw new Error('Invalid XLSX selection summary');
        return {...page,expected:{id:sessionId,generation:validationGeneration,environmentRevision}};
      }
      if (request.view === 'xlsx-agent-ast') {
        if(!recordInput(request.selector))throw new TypeError('XLSX 读取范围必须是对象');
        const {maxBytes,...selector}=request.selector;
        const readSelection=()=>{
          if(selector?.scope==='dependencies'){
            if(selector.cell!==undefined){
              const response=readXlsxAgentView(book.current,{...selector,scope:'precedents'},options.formulaEnvironment);
              return {...response,xlsx:{...response.xlsx,scope:'dependencies'}};
            }
            if(typeof selector.sheetId!=='string')throw new TypeError('Missing worksheet id');
            return {kind:'xlsx.ast-selection',xlsx:sheetDependencies(book.current,{...queryPage(selector),sheetId:selector.sheetId},request.signal??options.signal)};
          }
          if(selector?.scope==='compatibility')
            return {kind:'xlsx.ast-selection',xlsx:compatibilityPage(book.current,queryPage(selector),request.signal??options.signal)};
          if(selector?.scope==='changeLog')
            return {kind:'xlsx.ast-selection',xlsx:publications.read(selector,validationGeneration)};
          if(selector?.scope==='calculation'){
            const {scope,sheetId,cell,...other}=selector;
            if(Object.keys(other).length || typeof sheetId!=='string'|| typeof cell!=='string' || !sheetAddress(cell))
              throw new TypeError('Invalid calculation selector');
            const view=agentCell(readXlsxAgentView(book.current,{scope:'cell',sheetId,cell},options.formulaEnvironment).xlsx);
            const key=sheetId+'!'+view.reference;
            return {kind:'xlsx.ast-selection',xlsx:{scope,sheetId,cell:view.reference,generation:validationGeneration,
              evaluationEpoch,source:view.resultSource,issue:view.calculationIssue,
              ...verified?.summary, ...verified?.entry(key) ?? {execution:'unverified'}}};
          }
          if ((selector.scope==='cell'||selector.scope==='search') && selector.locator!==undefined) {
            const {locator,...selection}=selector;
            if(typeof locator!=='boolean') throw new TypeError('Invalid cell locator option');
            const view=readXlsxAgentView(book.current,selection,options.formulaEnvironment);
            if(!locator)return view;
            const condition=(sheetId: string,cell: string)=>({sheetId,cell,locator:cellLocator(sheetId,cell)});
            if(selection.scope==='cell'&&typeof selection.sheetId!=='string')throw new Error('Invalid cell selection');
            const guards=selection.scope==='search'
              ? {items:view.xlsx.items?.map(hit=>{
                  if (!hit || typeof hit!=='object' || !('sheetId' in hit) || typeof hit.sheetId!=='string'
                      || !('reference' in hit) || typeof hit.reference!=='string') throw new Error('Invalid XLSX search result');
                  return {...hit,precondition:condition(hit.sheetId,hit.reference)};
                })}
              : {precondition:condition(String(selection.sheetId),agentCell(view.xlsx).reference)};
            return {...view,xlsx:{...view.xlsx,...guards,generation:validationGeneration}};
          }
          if (selector?.scope==='availability') {
            const {scope,commandKind,sheetId,parameters,...unexpected}=selector;
            if(Object.keys(unexpected).length || typeof commandKind!=='string' || commandKind.length>128 ||
              sheetId!==undefined && typeof sheetId!=='string') throw new TypeError('Invalid command availability selector');
            const entry=xlsxCommands.find(item=>item.kind===commandKind);
            const reason=entry && 'reason' in entry?entry.reason:undefined;
            const sheet=sheetId===undefined?undefined:book.current.worksheets.get(sheetId);
            if(!entry?.agent || options.authorize&&!options.authorize(commandKind))
              return {kind:'xlsx.ast-selection',xlsx:{scope,commandKind,status:!entry?.agent?'unsupported':'forbidden',
                ...(reason && {reason}),...(entry?.agent && {code:'XLSX_FORBIDDEN'})}};
            const signature=!!book.current.source.signatureParts.length;
            const paged=[...book.current.worksheets.values()].filter(s=>s.pages);
            const cells=paged.reduce((n,s)=>n+s.cells.length,0);
            const limit=options.maxPromotionCells??250000;
            if(parameters!==undefined && (!recordInput(parameters)||
              Object.keys(parameters).some(key=>!['cell','value','formula','range','content','startCell'].includes(key))||
              encodeCommand(parameters).byteLength>32768))throw new TypeError('Invalid preflight arguments');
            if(missing && (sheetId===undefined || sheet) && (!signature || commandKind==='document.removeDigitalSignatures'))
              return {kind:'xlsx.ast-selection',xlsx:{scope,commandKind,sheetId,status:'protected',code:missing.code,reason:missing.message}};
            const probe=validProbe(commandKind,sheetId,parameters);
            const required=parameters===undefined ? paged : gridExpansionPlan(book.current,probe);
            const expansionCells=required.reduce((n,s)=>n+s.cells.length,0);
            const cell=probe.cell;
            const address=cell ? sheetAddress(cell) : undefined;
            const cellEdit=['sheet.setCell','sheet.setTypedCell'].includes(commandKind) && address && sheet;
            const checkBox=commandKind==='sheet.setCellCheckbox' && address && sheet;
            const final=commandKind!=='workbook.setFinal'&&workbookIsFinal(book.current.workbook);
            const restricted=book.current.workbook.security?.protection?.lockStructure&&changesWorkbookStructure(commandKind)||
              protectedSheetCommand(sheet?.protection,commandKind)||
              checkBox&&cell&&sheet.protection?.sheet&&!sheet.cellPresentations?.get(cell.toUpperCase())?.resolvedStyle?.cellControl||
              (cellEdit||checkBox)&&cell&&!sheet.opaqueSource&&cellAccess(book.current,sheet,{...address,reference:cell.toUpperCase()}).protectedCell;
            let invalid: { retryable: boolean; anchor?: string; range?: string; code: string; cell: string; field: string; } | undefined;
            const scalar = commandKind==='sheet.setCell' && parameters?.value!==undefined ||
              commandKind==='sheet.setTypedCell' && parameters?.content!==undefined;
            if (scalar && cell && sheet && !final && !restricted && !signature && !sheet.opaqueSource) {
              let edit:Extract<SingleEdit,{kind:'sheet.setCell'|'sheet.setTypedCell'}>|undefined;
              try {
                const input=readEdit({...parameters,kind:commandKind,sheet:sheetId,sheetId});
                if(input.kind==='sheet.setCell'||input.kind==='sheet.setTypedCell'){
                  edit=input;
                  validateScalarInput(book.current,input);
                }
              } catch (error) {
                if(!edit)invalid={code:'XLSX_INVALID_ARGUMENT',cell,field:commandKind==='sheet.setTypedCell'?'content':'value',retryable:false};
                else if(recordInput(error))invalid=scalarFailure(error,edit);
                else throw error;
              }
            }
            const status=!entry?.agent?'unsupported':options.authorize&&!options.authorize(commandKind)?'forbidden':
              signature&&commandKind!=='document.removeDigitalSignatures'?'signed':
              sheetId!==undefined&&!sheet?'unknown-sheet':sheet?.opaqueSource?'unreadable':
              final?'final':invalid?'requires-command-check':restricted?'protected':
              expansionCells&&!['workbook.recalculate','sheet.recalculate','workbook.setCalculation'].includes(commandKind)
                ?expansionCells>limit?'limited':'may-expand':
                cellEdit && commandKind==='sheet.setCell' && parameters?.value!==undefined && !parameters.formula
                  && !sheet.mergedRanges?.length && !sheet.dataValidations?.length && !book.current.workbook.advancedData?.pivotTables.some(table=>table.sourcePart===sheet.partPath) &&
                  !summaryCell(sheet.cells,address)?.formulaMembership ? 'available' : 'requires-command-check';
            return {kind:'xlsx.ast-selection',xlsx:{scope,commandKind,sheetId,...(!request.savedRead && {generation:validationGeneration}),
              status,...invalid,loadMode:sheet?.pages?'paged':cells?'mixed':'full',pagedCells:cells,expansionCells,limit,
              ...(status==='limited'&&{code:'XLSX_GRID_NEEDS_FULL_LOAD',alternative:'Use a local scalar edit or reopen with a higher expansion budget.'}),
              ...(status==='forbidden'&&{code:'XLSX_FORBIDDEN'}),...(status==='protected'&&{code:'XLSX_PROTECTED'}),
              ...(status==='signed'&&{code:'XLSX_SIGNED'}),
              ...(status==='final'&&{code:'XLSX_FINAL'}),
              ...(!request.savedRead && !invalid && cellEdit && sheetId && cell && !['forbidden','protected','signed','final','unreadable'].includes(status) &&
                {precondition:{sheetId,cell,locator:cellLocator(sheetId,cell)}}),
              ...(reason && {reason})}};
          }
          if (selector?.scope==='changes') {
            const {scope,offset,limit,section,...other}=selector;
            if (Object.keys(other).length || offset!==undefined&&typeof offset!=='number'||limit!==undefined&&typeof limit!=='number'
              ||section!==undefined&&(typeof section!=='string'||!['nodes','parts','references','imports','structural'].includes(section)))
              throw new TypeError('Invalid changes selector');
            return {kind:'xlsx.ast-selection',xlsx:{scope,...session.changes({generation:validationGeneration,...optionalField('offset', offset),...optionalField('limit', limit),...optionalField('section', section)})}};
          }
          const view=readXlsxAgentView(book.current, selector, options.formulaEnvironment);
          if (selector?.scope==='diagnostics' && options.layoutMetrics?.substitutions)
            return {...view,xlsx:{...view.xlsx,fontSubstitutions:session.layoutDiagnostics().slice(0,32)}};
          return view;
        };
        if(maxBytes!==undefined&&(typeof maxBytes!=='number'||!Number.isSafeInteger(maxBytes)||maxBytes<1024||maxBytes>1048576))
          throw new RangeError('Invalid XLSX page byte budget');
        const view=readSelection();
        if(maxBytes!==undefined && Buffer.byteLength(JSON.stringify(view.xlsx))>maxBytes)
          throw Object.assign(new RangeError('本页超出字节预算，请减少 limit 或缩小范围'),{code:'XLSX_READ_BUDGET'});
        return request.pinAst ? {...view,astStamp:[sessionId,validationGeneration,readContext(),environmentRevision,providerRevision,
          selector.scope==='calculation'?evaluationEpoch:0]}:view;
      }
      if (request.view === 'selection-smart-fill') {
        // After dragging the fill handle, the destination is already populated.
        // Infer from the seed and blanks of the same replaceable gesture.
        const gesture=request.fillInteraction;
        if(gesture!==undefined&&typeof gesture!=='string')throw new TypeError('Invalid fill interaction');
        const prior=gesture===undefined?undefined:replaceableInteraction({xlsxInteraction:{id:gesture,replace:true}});
        const plan=planXlsxSmartFill(prior?.before.ast??book.current,request,cellLocator);
        if(prior&&'command' in plan&&plan.command)return {...plan,command:{...plan.command,xlsxInteraction:{id:gesture,replace:true}}};
        return plan;
      }
      if (request.view === 'selection-reference') return readXlsxAgentSelection(book.current, request, options.formulaEnvironment);
      if (request.view === 'rtd-feed') {
        if (typeof request.connection !== 'string' || !request.connection || request.connection.length > 64) throw new TypeError('Invalid real-time connection');
        if (request.payload === null && request.connection !== rtdConnection) return { connected: Boolean(rtd) };
        rtd = request.payload === null ? undefined : readXlsxRtdFeed(request.payload);
        environmentRevision++;
        pending = undefined;
        rtdConnection = rtd ? request.connection : undefined;
        rtdProjection = undefined;
        return { connected: Boolean(rtd) };
      }
      if (request.view === 'worksheet-attachment') {
        if(typeof request.sheet!=='string')throw new Error('The selected attachment is unavailable');
        const drawing = book.current.worksheets.get(request.sheet)?.drawings?.find(item=>item.id===request.drawingId && item.kind==='attachment');
        const attached = drawing?.attachment;
        const bytes = attached && !attached.unavailable && !attached.external && !attached.linked && !attached.autoLoad
          && attached.partPath && sourceEntries.get(attached.partPath);
        const attachment = bytes && readOfficeFileAttachment(bytes);
        if(!attachment) throw new Error('The selected attachment is unavailable');
        return { name:attachment.name,base64:Buffer.from(attachment.bytes).toString('base64'),
          byteLength:attachment.bytes.byteLength,sha256:createHash('sha256').update(attachment.bytes).digest('hex') };
      }
      if (request.view === 'sheet-copy-package') {
        if (encryptedSource) throw new Error('请先另存一份已解除加密的工作簿，再复制其中的工作表。');
        return withSourceView((entries: Map<string, Uint8Array>)=>exportXlsxWorksheetCopy(entries,book.current,request.sheet,request.peers));
      }
      if (request.view === 'shareRange') return readXlsxRangeSharing(book.current,request,createEmptyXlsxDocumentSession);
      if (request.view === 'surveyIntake') return readXlsxSurveyIntake(book.current,request);
      if (request.view === 'textConnectionImport') {
        const {connectionId,name,base64}=request;
        if(typeof connectionId!=='number'||typeof name!=='string'||typeof base64!=='string')throw new TypeError('Invalid text connection');
        return planTextConnectionImport(book.current.workbook,{connectionId,name,base64});
      }
      if (request.view === 'xmlMap') return withSourceView(entries=>readXlsxXmlMap(entries,book.current,request));
      if (request.view === 'foreign-clipboard') return { content: readForeignClipboardSource(book.current,request,options.formulaEnvironment) };
      if (request.view === 'foreign-paste') return planForeignClipboardPaste(book.current.workbook.properties.dateSystem,request,
        typeof request.sheet==='string' ? book.current.worksheets.get(request.sheet) : undefined);
      if (['textToColumns', 'delimitedTarget', 'duplicateRows', 'duplicateCells'].includes(request.view)) return readXlsxDataTool(book.current,readDataRequest(request),options.formulaEnvironment??{});
      if (['categorizedSubtotal', 'consolidateRanges', 'cleanupPreview'].includes(request.view)) return readXlsxAnalysisTool(book.current,request,options.formulaEnvironment);
      if (request.view === 'pivotSource' || request.view === 'pivotPlan') return readXlsxPivotTool(book.current,request);
      if (request.view === 'pivotRevision') return readXlsxPivotRevision(book.current,request);
      if (request.view === 'pivotFieldFilter') return readXlsxPivotFieldFilter(book.current,request);
      if (request.view === 'pivotSlicerOptions') return readXlsxPivotSlicerOptions(book.current,omitUndefined({sheetId:readOptionalText(request.sheetId),pivotId:readOptionalText(request.pivotId),cell:readOptionalText(request.cell)}));
      if (request.view === 'protection-verifier') {
        const {sheetId=null,unlock,salt,digest}=request;
        if(sheetId!==null&&typeof sheetId!=='string'||typeof salt!=='string'||typeof digest!=='string'||Buffer.from(digest,'base64').length!==64
          || Buffer.from(salt,'base64').length!==16) throw new Error('无效的保护参数');
        const prior=sheetId===null ? book.current.workbook.security.protection.workbookVerifier
          : book.current.worksheets.get(sheetId)?.protection?.verifier;
        const verifier=unlock && prior?.kind==='modern' ? prior : undefined;
        if(unlock && (!verifier||verifier.algorithm!=='SHA-512'||verifier.salt!==salt||(verifier.spinCount??0)>1000000))
          throw new Error('无法验证此保护方式');
        const spinCount=verifier ? verifier.spinCount??0 : 100000;
        const index=Buffer.alloc(4);
        let hash=Buffer.from(digest,'base64');
        for(let i=0;i<spinCount;i++) {
          if(i%1024===0)request.signal?.throwIfAborted();
          index.writeUInt32LE(i);
          hash=createHash('sha512').update(hash).update(index).digest();
        }
        if(!verifier) return {verifier:{kind:'modern',algorithm:'SHA-512',salt,spinCount,hash:hash.toString('base64')}};
        const expected=Buffer.from(verifier.hash,'base64');
        if(expected.length!==hash.length || !timingSafeEqual(expected,hash)) throw new Error('密码不正确');
        return {unlockTicket:protectionTicket(sheetId,verifier)};
      }
      if (request.view === 'recordForm') return readXlsxRecordForm(book.current,{...optionalField('sheetId', readOptionalText(request.sheetId)),...optionalField('range', readOptionalText(request.range))});
      if (request.view === 'selection-remove')return selectionRemovalPlan(book.current,request,options.formulaEnvironment);
      if (request.view === 'validationOptions') return readXlsxValidationOptions(book.current, request, options);
      if (request.view === 'validateInput') {
        const command = readEdit(request.command,options.authorize);
        const base = replaceableInteraction(command)?.before ?? snapshot();
        const commands = command.kind === 'document.batch' ? validateDocumentBatch(command) : [command];
        // A cell write can depend on a preceding addition, move or rename.
        // Validate the full ordered transaction on the same reserved sheet IDs.
        const preview = commands.some(item => validationPreviewCommands.has(item.kind));
        if (preview && !command.revisionIdentity && !command.validationApproval) {
          const plan=mutate(structuredClone(command),{planOnly:true});
          if(!pending||!('token' in plan))throw new Error('XLSX edit plan is unavailable');
          return {issues:structuredClone(pending.transaction.validationIssues),approval:{
            generation: validationGeneration, command:validationFingerprint(command), proof:approvalProof(command), plan:plan.token,
          }};
        }
        const issues = preview ? applyXlsxTransaction({...base,ast:reserveXlsxWorkbookSheetIds(base.ast,issuedSheetIdCeiling)},command,{
          filePath,options:{...options,cellLocator,authorizeUnlock},validationGeneration,calculateFeed,
          collectValidation:true,allocateObjectIdentity:xlsxObjectIdentityAllocation().allocate,
        }).validationIssues : [];
        return { issues, approval: { generation: validationGeneration, command: validationFingerprint(command), proof: approvalProof(command) } };
      }
      const live = liveWorkbook();
      const view=request.view==='print'||request.view==='camera' ? printWorkbook(live) : live;
      if(request.view==='print')request.signal?.throwIfAborted();
      const projected=readWorkbookView(view, request, options.layoutMetrics,
        live === book.current ? options.formulaEnvironment ?? { documentPath: filePath } : feedEnvironment(rtd),
        displayWindow,[validationGeneration,environmentRevision,providerRevision]);
      if(request.view==='print'||request.view==='camera'){
        request.signal?.throwIfAborted();
        checkRevision(request.expected);
        if(view!==live)printCache={source:live,view};
      }
      if(request.view==='grid' && typeof request.sheet==='string' && projected && typeof projected==='object' && 'rows' in projected && isList(projected.rows)) {
        const sheet=live.worksheets.get(request.sheet);
        if(sheet) {
          return {...projected,rows:projected.rows.map(row=>!('cells' in row)?row:{...row,cells:row.cells.map(c=>{
            if(!('formula' in c)||!c.formula||!('row' in c)) return c;
            const source=summaryCell(sheet.cells,c);
            if(!source)return c;
            const manual=live.workbook.calculation?.mode==='manual' && live.workbook.calculation.calculationCompleted===false;
            const issues=cellFormulaRisks(source.formula?.text,'window' in projected?projected.window?.functions:undefined);
            return {...c,...(manual&&!('calculationIssue' in c&&c.calculationIssue)&&calculationStatus(live,sheet,source,options.formulaEnvironment)),
              ...(issues?.length&&{compatibility:issues})};
          })})};
        }
      }
      return projected;
    },
    async validateSchema(request: DocumentFields, signal?: AbortSignal) {
      const { validateOoxmlSchema } = await import('@mokrew/document/opc/ooxml/schemaValidation');
      signal?.throwIfAborted();
      const entries = materializedEntries();
      const { contentTypes } = parseOoxmlPackageModel(entries);
      if (request.part !== undefined && (typeof request.part !== 'string' || !entries.has(request.part))) {
        throw new Error('当前工作簿中没有此 XML 部件');
      }
      const paths = request.part === undefined ? [...entries.keys()] : [request.part];
      const parts = paths.map(path => ({ path, ...optionalField('contentType', ooxmlContentTypeForPart(contentTypes, path)) }));
      return validateOoxmlSchema(entries, parts, book.current.workbook.conformance, signal);
    },
    inspectPackage(request: DocumentFields, signal?: AbortSignal) {
      if(request.view==='workbook-package'&&request.section==='thumbnail'){
        checkRevision();
        signal?.throwIfAborted();
        return xlsxThumbnail(sourceEntries,book.current.workbook.extensions?.media,request.source??'');
      }
      if (packageSnapshot?.ast !== book.current || packageSnapshot.source !== sourceEntries) {
        packageSnapshot = { ast: book.current, source: sourceEntries, entries: materializedEntries() };
      }
      return request.view === 'workbook-compatibility' ? compatibilityInspection(packageSnapshot.entries, request, signal)
        : packageInspection(packageSnapshot.entries, state().dirty, request, book.current, signal);
    },
    auditWorkbook(request: NonNullable<Parameters<typeof auditXlsxWorkbook>[1]>) {
      return auditXlsxWorkbook(materializedEntries(), request);
    },
    rowStatus(sheetId: string,row: number) {
      checkRevision();
      if (!Number.isInteger(row) || row<1 || row>1048576) throw new RangeError('Invalid worksheet row');
      const sheet=book.current.worksheets.get(sheetId);
      if (!sheet) return {state:'unsupported'};
      if (sheet.opaqueSource) {
        const problem=book.current.parseDiagnostics?.find(item=>item.partPath===sheet.partPath);
        return {state:problem?'failed':'unsupported',partPath:sheet.partPath,...(problem && {reason:problem.message})};
      }
      if (sheet.pages) return {state:sheet.pages.rowStatus(row)};
      return {state:sheet.cells.some(c=>c.row===row)?'loaded':'empty'};
    },
    resourceStatus(partPath: string) {
      checkRevision();
      const path=normalizePartPath(partPath);
      if (!path || !sourceEntries.has(path)) return {state:'missing'};
      return ooxmlResourceStatus(sourceEntries,path) ?? {state:book.current.source.xmlParts.has(path)?'xml':'loaded'};
    },
    readPart(partPath: string) {
      const normalized = normalizePartPath(partPath);
      if (!normalized) throw new Error(`Invalid OOXML part path: ${partPath}`);
      const bytes = ooxmlResourceStatus(sourceEntries,normalized) && !book.current.source.xmlParts.has(normalized)
        ? sourceEntries.get(normalized) : materializedEntries().get(normalized);
      if (!bytes) throw new Error(`OOXML part is missing: ${partPath}`);
      return Buffer.from(bytes);
    },
    readPreviewResource(resourceId: string) {
      const normalized = normalizePartPath(resourceId);
      if (!normalized || normalized !== resourceId) throw new Error(`Invalid OOXML preview resource path: ${resourceId}`);
      const live=liveWorkbook();
      const resources = live.preview.deferred && printCache?.source===live
        ? printCache.view.preview.resources
        : session.preview({ resourceUrlBuilder: () => '' }).resources;
      const resource = Object.hasOwn(resources,normalized) && resources[normalized];
      if (!resource) throw new Error(`OOXML preview resource was not found: ${resourceId}`);
      const data=!live.source.xmlParts.has(normalized) && sourceEntries.get(normalized);
      return Object.freeze({ bytes:data ? Buffer.from(data) : session.readPart(normalized), mimeType:resource.mimeType });
    },
    // The compiler shares unchanged member buffers internally. A consumer
    // requesting every part owns its copy, just as it does with readPart().
    entries() {
      checkRevision();
      return new Map(Array.from(materializedEntries(), ([part, bytes]) => [part, Buffer.from(bytes)]));
    },
    close() {
      displayWindow.clear();
      approvalKey.fill(0);
      pending = undefined;
      handles = new Map<string, { sheetId: string; cell: string; }>();
      expiredHandles.clear();
      verified=observationConflict=undefined;
      publications.clear();
      audit.length = 0;
      originalAst = undefined;
      originalEntries = new Map<string, Uint8Array<ArrayBufferLike>>();
      originalBytes = undefined;
      physicalEntries = [];
      preserveCompatibility = entries=>entries;
      packageInspection = workbookPackageInspection([]);
      compatibilityInspection = workbookCompatibilityInspection();
      retainedParts.clear();
      historyOffset = 0;
      historyBytes = 0;
      budget.reset();
      sourceEntries = new Map<string, Uint8Array<ArrayBufferLike>>();
      packageSnapshot = undefined;
      rtd = undefined;
      rtdConnection = undefined;
      rtdProjection = undefined;
      publication = {direction:'closed',result:{}};
      printCache = undefined;
      pendingCalculation = saveCandidate = receipt = savedParts = undefined;
      active = undefined;
      history = [];
      cursor = 0;
      cleanCursor = 0;
      recentCell = undefined;
    },
  };
  return Object.freeze(session);
}

export async function createXlsxDocumentSessionWithPassword(filePath: string, input: Uint8Array, options: SessionOptions & EncryptionOptions = {}) {
  const { password, maxDecryptedBytes, maxEncryptedBytes, maxSpinCount, cryptography = officeCryptography, ...rest } = options;
  const decrypted = await decryptOfficeOpenXmlPackage(input, {
    ...optionalField('password', password),
    cryptography,
    ...(maxDecryptedBytes === undefined ? {} : { maxDecryptedBytes }),
    ...(maxEncryptedBytes === undefined ? {} : { maxEncryptedBytes }),
    ...(maxSpinCount === undefined ? {} : { maxSpinCount }),
  });
  return createXlsxDocumentSession(filePath, decrypted, { ...rest, cryptography, encryptedSource: true });
}
