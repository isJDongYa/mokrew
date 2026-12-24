import type {DocumentFields} from '@mokrew/contracts/document-engine';
import type {SingleEdit,SpreadsheetEdit,BatchEdit} from './editor/commands.js';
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
import { exposeXlsxSnapshot } from './ast/workbookAst.js';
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
function singleEdit(value:object,index=0):value is SingleEdit {
  if(!recordInput(value)||typeof value.kind!=='string'||value.kind==='document.batch')return false;
  try {
    validateEnvelope(value);
    if (!commandKinds.has(value.kind))
      throw Object.assign(new Error('Unsupported XLSX command: '+value.kind),{code:'XLSX_UNSUPPORTED_COMMAND'});
  } catch(error) {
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

function batchEdit(value:object):value is BatchEdit {
  if(!recordInput(value)||value.kind!=='document.batch')return false;
  validateEnvelope(value);
  if(!isList(value.commands))return false;
  for(const [index,command] of value.commands.entries()){
    if(recordInput(command)&&command.kind==='document.batch')throw new TypeError('Nested document batches are not supported');
    if(!recordInput(command)||!singleEdit(command,index))
      throw new TypeError('Document batch command '+index+' must be an edit command object');
  }
  return true;
}

function readEdit(input:unknown):SpreadsheetEdit {
  if(recordInput(input)&&(batchEdit(input)||singleEdit(input)))return input;
  throw new TypeError('Invalid XLSX command');
}

export function createXlsxDocumentSession(filePath: string, input: Uint8Array, options: Record<string, any> = {}) {
  return openSession(filePath,Buffer.from(input),options);
}

export function createEmptyXlsxDocumentSession(filePath='Book1.xlsx',options: Record<string, any>={}) {
  return openSession(filePath,undefined,options);
}

function openSession(filePath: string,originalBytes: Uint8Array | undefined,options: Record<string, any>) {
  if (documentFormat(filePath) !== 'xlsx') throw new Error('XLSX document session requires a SpreadsheetML package extension');
  options.signal?.throwIfAborted();
  let { entries: originalEntries, physicalEntries } = originalBytes
    ? openXlsxPackage(originalBytes,options.archiveLimits,options.signal,options.deferredResources ?? options.paged===true)
    : {entries:createBlankXlsxParts(),physicalEntries:[]};
  let packageInspection = workbookPackageInspection(physicalEntries);
  let compatibilityInspection = workbookCompatibilityInspection();
  let preserveCompatibility = retainWorkbookCompatibilityLexicals(originalEntries);
  let packageSnapshot: {ast:typeof documentAst;source:ReadonlyMap<string,Uint8Array>;entries:ReturnType<typeof materializeXlsxWorkbookAst>}|undefined;
  let sourceEntries:ReadonlyMap<string, Uint8Array> = originalEntries;
  let documentAst = parseXlsxWorkbookAst(sourceEntries, filePath, options);
  // Keep the byte baseline of an untouched package. The application and
  // isolated readers resolve an explicit automatic load before publishing
  // the first revision. Inspection sessions can still inspect stored caches.
  const retainedParts = new Set<string>();
  const load = documentAst.workbook.calculation;
  const missing = missingArrayProblem(documentAst);
  if (!missing && options.calculateOnOpen && load?.fullCalculationOnLoad && load.mode !== 'manual') {
    options.signal?.throwIfAborted();
    const calculated = recalculateXlsxAst(documentAst, { automatic: true }, options);
    options.signal?.throwIfAborted();
    documentAst = calculated.ast;
    // Keep the exact write set for a later edit, including dependent sheets
    // whose caches were already current by the time the author made that edit.
    for (const path of calculated.changedParts) retainedParts.add(path);
  }
  let originalAst = documentAst;
  let handles: import("./editor/handles.js").CellHandles = new Map();
  // Only retain an opaque ID, generation and cause for a bounded number of
  // expired observations. No deleted cell value or worksheet is retained.
  const expiredHandles = new Map();
  const switchHandles = (next: typeof handles, command?: Record<string, any>) => {
    if (handles===next) return;
    const kinds=command?.kind==='document.batch' ? command.commands.map((c: Record<string, any>)=>c.kind) : [command?.kind];
    for (const [id] of handles) if (!next.has(id)) {
      const reason=!command?'history-transition':kinds.length>1?'batch-replaced':
        /\.delete/u.test(command.kind)?'deleted':
        ['sheet.sortRange','sheet.removeDuplicates'].includes(command.kind)?'records-reordered':'replaced';
      expiredHandles.delete(id);
      expiredHandles.set(id,{reason,generation:validationGeneration+1});
      if (expiredHandles.size>4096) expiredHandles.delete(expiredHandles.keys().next().value);
    }
    for(const id of next.keys()) expiredHandles.delete(id);
    handles=next;
  };
  let pending: any, observationConflict: any;
  let verified: any;
  let evaluationEpoch=0;
  // A destination or recipient change replaces the prior dialog's proposal.
  // Keep windows independent and never leave a dormant plan alive after eviction.
  const reviewWindows=new Map<string,symbol>();
  const publications=changeLog();
  const audit: Record<string, any>[] = [];
  const historyLimit = options.historyLimit ?? 1024;
  if (historyLimit !== Infinity && (!Number.isSafeInteger(historyLimit) || historyLimit < 1)) throw new RangeError('Invalid XLSX history limit');
  const byteLimit = options.historyByteLimit ?? 64 * 1024 * 1024;
  if (byteLimit !== Infinity && (!Number.isSafeInteger(byteLimit) || byteLimit < 0)) throw new RangeError('Invalid XLSX history byte limit');
  let restoringHistory = true;
  let historyBytes = 0;
  const budget = historyBudget(options.historyBudgets);
  const releaseHistory = (item: Record<string, any>) => {
    historyBytes -= item.bytes;
    budget.update(item.charge,-1);
  };
  // The budget measures the actual binary encoding of replay inputs, including
  // image buffers. AST nodes are structurally shared and not charged per snapshot.
  const discardRedo = () => {
    while (history.length > cursor) releaseHistory(history.pop()!);
  };
  let historyOffset = 0;
  const record = (kind: string,actor: string,summary: Record<string, any>,approved=false) => {
    audit.push(Object.freeze({kind,sessionId,generation:validationGeneration,actor,approved,
      time:new Date().toISOString(),parts:summary?.partCount ?? 0,nodes:summary?.nodeCount ?? 0}));
    if (audit.length > 1024) audit.shift();
  };
  let issuedSheetIdCeiling = xlsxWorkbookSheetIdCeiling(documentAst);
  let history: Record<string, any>[] = [];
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
  let publication = {direction:'initial',result:{}};
  let receipt: any, saveCandidate: any, pendingCalculation: any, savedParts: any, savedGeneration=0;
  let saveEpoch=0;
  const publish = (result: any,direction: string) => {
    publication = {direction,result};
    publications.append(validationGeneration,direction,result);
    verified = undefined;
    pendingCalculation = saveCandidate = receipt = undefined;
  };
  const approvalKey = randomBytes(32);
  const approvalProof = (command: Record<string, any>) => createHmac('sha256',approvalKey)
    .update(String(validationGeneration)).update(':').update(validationFingerprint(command as Parameters<typeof validationFingerprint>[0])).digest('base64url');
  let encryptedSource = options.encryptedSource === true;
  const sessionId = `xlsx:${nextDocumentGuid()}`;
  // The renderer sends a salted first digest on a transient read. Neither it
  // nor a password may be included in an edit, history or the XLSX package.
  const protectionTicket=(sheetId: string,verifier: any)=>createHmac('sha256',approvalKey)
    .update(JSON.stringify(['unlock-v1',sessionId,validationGeneration,sheetId,verifier])).digest('base64url');
  const authorizeUnlock=(ast: Record<string, any>,input: Record<string, any>)=>{
    if (!input.unlockTicket) return false;
    const book=input.kind==='workbook.setSecurity';
    if(!book && (input.kind!=='sheet.setProtection'||typeof input.sheetId!=='string')) return false;
    const verifier=book ? ast.workbook.security.protection.workbookVerifier : ast.worksheets.get(input.sheetId)?.protection?.verifier;
    return !!verifier && input.unlockTicket===protectionTicket(book?null:input.sheetId,verifier);
  };
  const cellLocator=(sheetId: string,cell: string)=>createHmac('sha256',approvalKey)
    .update(JSON.stringify(['cell-v1',sessionId,validationGeneration,sheetId,cell])).digest('base64url');
  const sourceDigest = originalBytes && createHash('sha256').update(originalBytes).digest('hex');
  const withPreview = (ast: typeof documentAst) => {
    if (!ast.preview.deferred) return ast;
    throw Object.assign(new Error('XLSX preview was disabled for this session. Use readWorkbookPage or an AST query.'),
      {code:'XLSX_PREVIEW_DISABLED'});
  };

  let recentCell: import('./spreadsheet/calculationTypes.js').CalculationOptions['recentCell'];
  let rtd: ReturnType<typeof readXlsxRtdFeed>|undefined;
  let rtdConnection: any;
  let rtdProjection: {source:typeof documentAst;ast:typeof documentAst}|undefined;
  const feedEnvironment = (reader?: ReturnType<typeof readXlsxRtdFeed>) => ({ documentPath: filePath, ...options.formulaEnvironment, rtd: reader });
  const calculateFeed = (ast: typeof documentAst, reader: ReturnType<typeof readXlsxRtdFeed>) => recalculateXlsxAst(ast, { references: xlsxRtdReferences(ast), providerRefresh: true },
    { ...options, formulaEnvironment: feedEnvironment(reader) });
  const liveWorkbook = () => {
    if (missing || !rtd || documentAst.workbook.calculation?.mode === 'manual') return documentAst;
    if (rtdProjection?.source !== documentAst) {
      const { ast: live } = calculateFeed(documentAst, rtd);
      rtdProjection = { source: documentAst, ast: live === documentAst ? { ...live } : live };
    }
    return rtdProjection.ast;
  };
  const snapshot = () => Object.freeze({ ast: documentAst, sourceEntries, recentCell, handles });
  const updateHistorySnapshot = () => {
    if (history[cursor - 1]) history[cursor - 1] = Object.freeze({ ...history[cursor - 1], after: snapshot() });
    if (history[cursor]) history[cursor] = Object.freeze({ ...history[cursor], before: snapshot() });
  };
  // Read through a private source AST draft. Discard it after projecting;
  // never compile the workbook as a side effect of a query.
  const withSourceView = <T>(project: (entries: Map<string, Uint8Array>) => T, ast = documentAst): T =>
    projectXlsxSourceParts(ast.source.xmlParts, sourceEntries, draft => {
      bindXlsxDomainEdits(draft,ast,options);
      return project(draft);
    });
  // Keep at most one derived layout. Never replace the session AST, enable
  // the interactive preview or attach the layout to undo/redo snapshots.
  let printCache: any;
  const printWorkbook = (ast: typeof documentAst & Parameters<typeof projectDeferredPrint>[2]) => {
    if (!ast.preview.deferred) return ast;
    if (printCache?.source === ast) return printCache.view;
    const preview = withSourceView(draft => projectDeferredPrint(filePath, draft, ast, xlsxPreviewSource(draft)), ast);
    return {...ast,preview};
  };
  const materializedEntries = () => preserveCompatibility(materializeXlsxWorkbookAst(documentAst, sourceEntries, options));
  const restore = (value: Record<string, any>) => {
    documentAst = value.ast;
    sourceEntries = value.sourceEntries;
    recentCell = value.recentCell;
    switchHandles(value.handles ?? new Map());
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
  const serializableAst = () => cursor === cleanCursor || documentAst.source.signatureParts.length
    ? documentAst : reserveXlsxWorkbookSheetIds(documentAst, issuedSheetIdCeiling);
  // Serialization, encrypted serialization and the explicit compiler all run
  // the same plan check. Only the caller responsible for writing confirms it.
  const serializePackage = (context?: Record<string, any>) => compileSnapshot({saveSignal:context?.signal},false,context?.purpose==='save').bytes;
  // A retry of one unchanged draft may reuse its private calculation. An
  // observation or a failed compiler cannot publish that result to the AST.
  function calculationForOutput(ast: typeof documentAst,signal: AbortSignal) {
    signal?.throwIfAborted();
    const previous=pendingCalculation;
    const context=readContext();
    if (previous && previous.root===documentAst && previous.generation===validationGeneration &&
        previous.environment===environmentRevision && previous.epoch===evaluationEpoch &&
        previous.context===context && previous.provider===providerRevision)
      return previous.value;
    const value=calculateBeforeSave(ast,signal);
    pendingCalculation=value && {root:documentAst,generation:validationGeneration,
      environment:environmentRevision,epoch:evaluationEpoch,context,provider:providerRevision,value};
    return value;
  }
  // Reuse the explicit command's binding, diagnostics and completion rules.
  // Only the output being persisted sees this candidate until acknowledgement.
  function calculateBeforeSave(ast: typeof documentAst,signal=options.signal) {
    const settings=ast.workbook.calculation;
    if (settings?.mode!=='manual' || !settings.calculateOnSave ||
        settings.calculationCompleted!==false || ast.source.signatureParts.length) return;
    const calculation=createCalculationRecord();
    const {working,result}=applyXlsxTransaction({...snapshot(),ast},{kind:'workbook.recalculate'},{
      filePath,options:{...options,signal,cellLocator,traceCalculation:calculation.record},validationGeneration,
      calculateFeed,allocateObjectIdentity:xlsxObjectIdentityAllocation().allocate,planValidation:true} as Parameters<typeof applyXlsxTransaction>[2]);
    signal?.throwIfAborted();
    return {working,result,calculation};
  }
  function adoptSavedCalculation(candidate: any) {
    if (!candidate) return;
    const {working,result,calculation}=candidate;
    if (result.changed) {
      documentAst=working.ast;
      sourceEntries=working.sourceEntries;
      for (const path of result.changedParts) retainedParts.add(path);
      validationGeneration++;
      publish(result,'derived');
      updateHistorySnapshot();
    }
    if (calculation.ran) verified=calculation.finish(validationGeneration,++evaluationEpoch);
  }
  const checkRevision = (expected?: {id?:string;generation?:number;environmentRevision?:number}) => {
    if (!documentAst) throw Object.assign(new Error('XLSX document session is closed'),{code:'XLSX_CLOSED'});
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
    if (ast !== documentAst) {
      // A published sheet id remains retired after undo, even when no
      // undoable entry owns this monotone change to workbook.xml.
      retainedParts.add(ast.source.workbookPart);
      documentAst = ast;
      updateHistorySnapshot();
    }
    cleanCursor = cursor;
  };
  const acceptSaved = (expected: Record<string, any>) => {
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
  function replaceableInteraction(command: Record<string, any>) {
    const interaction = command.xlsxInteraction;
    if (interaction?.replace !== true) return;
    const previous = history[cursor - 1];
    if (!previous || cursor !== history.length || cursor === cleanCursor || typeof interaction.id !== 'string'
        || previous.command.xlsxInteraction?.id !== interaction.id) {
      throw new Error('工作簿已更改，请重新填充或粘贴。');
    }
    return previous;
  }
  const mutate = (command: Record<string, any>, { derived = false, savedSheetIdCeiling = 0, savedObjectSeed, replaying = false, planOnly = false, candidate, actor = 'local', approved = false, signal }: { derived?: boolean; savedSheetIdCeiling?: number; savedObjectSeed?: any; replaying?: boolean; planOnly?: boolean; candidate?: any; actor?: string; approved?: boolean; signal?: AbortSignal } = {}) => {
    checkRevision();
    const operationSignal = signal && options.signal ? AbortSignal.any([signal,options.signal]) : signal ?? options.signal;
    operationSignal?.throwIfAborted();
    if (!command || typeof command.kind !== 'string') throw new TypeError('Invalid XLSX command');
    if(!replaying&&!planOnly) restoringHistory=false;
    const generation = validationGeneration;
    if (command.kind !== 'document.removeDigitalSignatures' && documentAst.source.signatureParts.length > 0) {
      throw Object.assign(new Error('This OOXML package is digitally signed and is read-only until its signatures are explicitly removed'),{code:'XLSX_SIGNED'});
    }
    const commandBytes = derived ? 0 : encodeCommand(command).byteLength;
    const replacement = derived || replaying ? undefined : replaceableInteraction(command);
    const before = replacement?.before ?? snapshot();
    const approval = command.validationApproval;
    if (!replaying && approval !== undefined && approval?.proof !== approvalProof(command)) {
      throw new Error('The spreadsheet changed before the data validation warning was accepted');
    }
    if (replaying && approval?.command === validationFingerprint(command as Parameters<typeof validationFingerprint>[0])) {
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
    }, readEdit(command), { filePath, options:{...options,signal:operationSignal,cellLocator,authorizeUnlock,traceCalculation:calculation.record}, validationGeneration, calculateFeed, allocateObjectIdentity: objectIdentities.allocate,
      replaying, planValidation:planOnly } as Parameters<typeof applyXlsxTransaction>[2]);
    operationSignal?.throwIfAborted();
    checkRevision({id:sessionId,generation});
    const { working, result: change, validationIssues } = transaction;
    if (planOnly) {
      const token = randomBytes(24).toString('base64url');
      if (validationIssues.some((item: Record<string, any>)=>item.code==='XLSX_MERGE_CONFIRMATION')) {
        for (const action of command.kind==='document.batch' ? command.commands : [command])
          if (action.kind==='sheet.mergeCells') action.discardCoveredContent=true;
      }
      pending = { token, command, generation, objectIdentities, transaction, actor, calculation };
      observationConflict=undefined;
      return Object.freeze({token,generation,revision:historyOffset+cursor,
        status:validationIssues.some((item: Record<string, any>)=>item.severity==='stop') ? 'blocked' : validationIssues.length ? 'confirmation' : change.changed ? 'ready':'unchanged',
        summary:summarizeXlsxChange(change),
        issues:structuredClone(validationIssues.slice(0,32)),issueCount:validationIssues.length,
        blocked:validationIssues.some((issue: Record<string, any>)=>issue.severity === 'stop')});
    }
    if (candidate) {
      const stop = validationIssues.find((issue: Record<string, any>)=>issue.severity==='stop');
      if (stop || validationIssues.length && !approved) {
        throw Object.assign(new Error('XLSX data validation requires review'),{code:(stop ?? validationIssues[0]).code ?? 'XLSX_VALIDATION',cell:(stop ?? validationIssues[0]).cell});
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
    const charge = !derived && historyCharge(command,change);
    documentAst = working.ast;
    issuedSheetIdCeiling = Math.max(ceiling, xlsxWorkbookSheetIdCeiling(documentAst));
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
    if (!derived) {
      let stored = command;
      if (replacement) {
        stored = {...command,xlsxInteraction:{id:command.xlsxInteraction.id}};
        if (approval) stored.validationApproval = {...approval,command:validationFingerprint(stored as Parameters<typeof validationFingerprint>[0])};
        releaseHistory(history[cursor - 1]!);
        history[cursor - 1] = Object.freeze({ before,after:snapshot(),command:stored,result,charge,bytes:commandBytes });
      } else {
        if (cleanCursor > cursor) cleanCursor = -1;
        discardRedo();
        history.push(Object.freeze({ before, after: snapshot(), command, result, charge, bytes:commandBytes }));
        cursor += 1;
      }
      historyBytes += commandBytes;
      budget.update(charge as Parameters<typeof budget.update>[0],1);
      while (history.length > historyLimit || historyBytes > byteLimit || budget.exceeded()) {
        const expired = history.shift()!;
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
      return exposeXlsxSnapshot({ ...result, summary, revision: historyOffset+cursor,generation:validationGeneration,
        status:documentAst.workbook.calculation?.calculationCompleted===false ? 'calculation-pending':'success',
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
        if (!documentAst || pin !== validationGeneration || epoch !== saveEpoch) return;
        restore(before);
        validationGeneration += 1;
        publish(result,'rollback');
        history = historyBefore!;
      },
    });
  };

  function bindOutput(bytes: Uint8Array,parts: ReadonlyMap<unknown, unknown>,ordinary=false,calculated: any) {
    const outputHash=createHash('sha256').update(bytes).digest('hex');
    const token=createHmac('sha256',approvalKey).update(JSON.stringify([filePath,sessionId,saveEpoch,validationGeneration,outputHash])).digest('base64url');
    receipt={generation:validationGeneration,outputHash,token,parts,calculated};
    if (ordinary) saveCandidate=receipt;
    return Object.freeze({...state(),receiptVersion:1,outputHash,token});
  }

  function changedPaths(){
    const planned = new Set(retainedParts);
    for (let i=0; i<cursor; i++) for (const part of history[i]!.result.changedParts) planned.add(part);
    return planned;
  }
  function preflightSave(rewrite=false){
    checkRevision();
    const unchanged=originalBytes && documentAst===originalAst && sourceEntries===originalEntries;
    if (rewrite || !unchanged) requireArrayFormulas(documentAst);
    checkWorkbookSave(documentAst,unchanged?new Set<string>():changedPaths(),rewrite);
  }

  function compileSnapshot({mode='incremental',strict=true,relocation,inspectCompatibility=false,saveSignal}: { mode?: 'full' | 'incremental'; strict?: boolean; relocation?: any; inspectCompatibility?: boolean; saveSignal?: AbortSignal }={},detached=false,ordinary=false) {
      const signal=saveSignal && options.signal ? AbortSignal.any([options.signal,saveSignal]) : saveSignal ?? options.signal;
      signal?.throwIfAborted();
      checkRevision();
      if (!['incremental','full'].includes(mode)) throw new TypeError('Invalid XLSX compilation mode');
      preflightSave(mode==='full'||!!relocation?.length);
      const planned=changedPaths();
      let ast = serializableAst();
      let inputs=sourceEntries;
      if (ast !== documentAst) planned.add(ast.source.workbookPart);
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
      if(calculated||relocation?.length)checkWorkbookSave(ast as Parameters<typeof checkWorkbookSave>[0],planned);
      const compatibility=inspectCompatibility ? compatibilitySummary(ast,signal) : undefined;
      let report: any;
      const inspect = (output: ReadonlyMap<string, Uint8Array>) => {
        report = xlsxCompileReport(originalEntries,output,planned,mode);
        checkOpaqueValues(originalAst, originalEntries, output, report.changed);
        if (strict && mode === 'incremental' && report.unplanned.length)
          throw Object.assign(new Error('Unexpected XLSX part changes · '+report.unplanned.join(', ')),
            {code:'XLSX_UNPLANNED_PART',parts:report.unplanned});
      };
      const finish = (bytes: Uint8Array) => {
        const parts = new Map(report.parts.filter((p: Record<string, any>)=>p.after).map((p: Record<string, any>)=>[p.path,p.after]));
        const sinceSaved = savedParts ? [...new Set([...savedParts.keys(),...parts.keys()])]
          .filter(path=>parts.get(path)!==savedParts.get(path)).sort() : report.changed;
        report=Object.freeze({...report,baseline:'opened',savedGeneration,
          changedSinceSaved:Object.freeze(sinceSaved)});
        if(compatibility)report=Object.freeze({...report,compatibility});
        return detached ? {bytes,report} : {bytes,report,revision:bindOutput(bytes,parts,ordinary,calculated)};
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
      const bytes = compileXlsxArchive(ast as Parameters<typeof compileXlsxArchive>[0],inputs,{...options,signal},{mode,preserveCompatibility,inspect});
      signal?.throwIfAborted();
      return finish(bytes);
    }

  function compressedCopy(request: Record<string, any>) {
    if (encryptedSource || documentAst.source.signatureParts.length)
      throw new Error('加密或签名的文件不能直接压缩导出');
    if (!/\.xlsx$/iu.test(filePath)) throw new Error('请先另存为 XLSX 文件');
    const {bytes}=compileSnapshot({},true);
    const expected={id:sessionId,generation:validationGeneration};
    const originalSize=bytes.length;
    const resources=new Map();
    const pictures=[];
    for(const sheet of documentAst.worksheets.values()){
      if(sheet.opaqueSource)continue;
      const items=removableObjects(documentAst,{sheetId:sheet.id,ranges:['A1:XFD1048576'],floatingOnly:true});
      for(const item of items){
        if(item.category!=='picture'||item.protected||!item.media||!['image/png','image/jpeg'].includes(item.mime!))continue;
        const size=sourceEntries.get(item.media)?.length;
        if(!size)continue;
        resources.set(item.media,size);
        pictures.push({sheetId:sheet.id,drawingId:item.id,name:item.name,media:item.media,size});
      }
    }
    const details={expected,originalSize,mediaBytes:[...resources.values()].reduce((a,b)=>a+b,0),
      filename:filePath.split(/[\\/]/u).pop()!.replace(/\.xlsx$/iu,'（已压缩）.xlsx')};
    if(request.inspect===true)return {...details,pictures};
    let output=bytes;
    const replacements=request.replacements??[];
    if(!Array.isArray(replacements)||replacements.length>pictures.length)throw new Error('压缩图片列表无效');
    if(replacements.length){
      checkRevision(request.expected);
      if(!request.expected)throw new Error('请先预览可压缩图片');
      const allowed=new Map(pictures.map(item=>[item.drawingId,item]));
      const commands=replacements.map(({drawingId,sheetId,mimeType,dataBase64})=>{
        const item=allowed.get(drawingId);
        if(!item||item.sheetId!==sheetId||!allowed.delete(drawingId)||!['image/png','image/jpeg'].includes(mimeType)||
          typeof dataBase64!=='string'||Buffer.byteLength(dataBase64,'base64')>=item.size)
          throw new Error('无效的压缩图片');
        return {kind:'sheet.replaceDrawingImage' as const,sheetId,drawingId,mimeType,dataBase64};
      });
      const plan=applyXlsxTransaction(snapshot(),{kind:'document.batch',commands},{
        filePath,options:{...options,cellLocator},validationGeneration,calculateFeed,
        allocateObjectIdentity:xlsxObjectIdentityAllocation().allocate,planValidation:true} as Parameters<typeof applyXlsxTransaction>[2]);
      if(plan.validationIssues.length)throw new Error('压缩图片未通过校验');
      const copy=reserveXlsxWorkbookSheetIds(plan.working!.ast,issuedSheetIdCeiling);
      output=compileXlsxArchive(withoutExcelRevisionPointer(copy),plan.working!.sourceEntries,options,{mode:'incremental',preserveCompatibility});
    }
    const best = recompressXlsxArchive(output, data =>
      openXlsxPackage(data,options.archiveLimits,options.signal).entries);
    const smaller=best.length<originalSize;
    return {...details,compressedSize:Math.min(originalSize,best.length),changed:smaller?replacements.length:0,
      ...(request.export===true&&smaller?{base64:Buffer.from(best).toString('base64')}:{})};
  }

  function semanticSummary(ast: Record<string, any>,request: Record<string, any>) {
    const sheet=ast.worksheets.get(request.sheet);
    if (!sheet || sheet.opaqueSource) throw new Error('Worksheet unavailable');
    const areas=selectionRanges(request.ranges);
    const start=Math.min(...areas.map(r=>r.start.row));
    const end=Math.max(...areas.map(r=>r.end.row));
    const first=request.nextRow ?? start;
    if (!Number.isSafeInteger(first)||first<start||first>end) throw new RangeError('Invalid selection cursor');
    const rows=[];
    let scanned=0,nextRow;
    const visible=request.visibleOnly===true;
    const shown=(c: Record<string, any>)=>{
      const layout=sheet.layout?.columns?.get(c.column);
      return !layout?.hidden && layout?.width!==0;
    };
    let at=summaryCellOffset(sheet.cells,{row:first,column:1});
    for(let i=summaryOffset(sheet.rows,first);i<sheet.rows.length;i++){
      const row=sheet.rows[i];
      if(row.index>end) break;
      const cells=[];
      while(at<sheet.cells.length && sheet.cells[at].row===row.index) cells.push(sheet.cells[at++]);
      if(request.windowed && (rows.length>=(request.windowRows??2048)||scanned+cells.length>16384)) {nextRow=row.index;break;}
      scanned+=cells.length;
      if (visible && (row.hidden || row.height===0)) continue;
      rows.push({index:row.index,cells:(visible?cells.filter(shown):cells).map(c=>({
        column:c.column,row:c.row,occupied:!!c.missingArray||!!c.formula||!!c.content&&c.content.kind!=='blank',
        rawValue:scalarValue(c,ast.sharedStrings),formula:c.formula?.text,
        calculationIssue:calculationStatus(ast as Parameters<typeof calculationStatus>[0],sheet,c,options.formulaEnvironment).calculationIssue,
      }))});
    }
    const manual=manualCalculationPending(ast,ast.workbook.calculation,sheet.id);
    return {...summarizeXlsxSelection(rows,request,manual),scanned,nextRow};
  }
  const session = {
    state,
    assertEditable:()=>requireArrayFormulas(documentAst),
    checkWorkbookSave:()=>preflightSave(),
    async reviewWorkbook(request: Record<string, any>) {
      checkRevision();
      const {signal}=request;
      signal?.throwIfAborted();
      const ast=documentAst,generation=validationGeneration,epoch=evaluationEpoch,context=readContext();
      const env=environmentRevision,provider=providerRevision;
      const key=request.stage==='calculate'&&request.viewId
        ? JSON.stringify([request.stage,request.viewId??'']) : undefined;
      const ticket=Symbol();
      if(key){
        reviewWindows.delete(key);
        if(reviewWindows.size>=32)reviewWindows.delete(reviewWindows.keys().next().value!);
        reviewWindows.set(key,ticket);
      }
      const valid=()=>(!key||reviewWindows.get(key)===ticket) &&
        ast===documentAst && generation===validationGeneration && epoch===evaluationEpoch &&
        env===environmentRevision && context===readContext() && provider===providerRevision;
      // Yield before binding an expensive target calculation. A cancelled
      // window must never promote its result into the official cache.
      await new Promise(resolve=>setImmediate(resolve));
      signal?.throwIfAborted();
      checkRevision({id:sessionId,generation,environmentRevision:env});
      const result=reviewWorkbook(ast,request as Parameters<typeof reviewWorkbook>[1],{generation,epoch,environmentRevision:env,providerRevision:provider,
        device:!!options.layoutMetrics,locale:options.formulaEnvironment?.locale,
        changed:ast===originalAst?new Set<string>():changedPaths()});
      signal?.throwIfAborted();
      if(!valid())throw Object.assign(new Error('工作簿或计算环境已变更。'),{code:'DOCUMENT_STALE_REVIEW'});
      return result;
    },
    visibleWorksheetCount: () => documentAst.workbook.sheets.filter((sheet) =>
      sheet.kind === 'worksheet' && !['hidden','veryHidden'].includes(sheet.state)).length,
    ast: () => exposeXlsxSnapshot(documentAst),
    capabilities() {
      return { ...xlsxProtocol, commands:xlsxCommands };
    },
    observeCell(sheetId: string,cell: string) {
      checkRevision();
      const address = Object.freeze({sheetId,cell});
      if (!lookupCell(documentAst,address as Parameters<typeof lookupCell>[1])) throw Object.assign(new Error('Missing XLSX cell'),{code:'XLSX_MISSING_CELL'});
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
          const next=plan.handleStep ? advanceHandles(observed as Parameters<typeof advanceHandles>[0],plan.handleStep,plan.working.ast) : observed;
          plan.working={...plan.working,handles:new Map([...plan.working.handles,...next])};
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
    prepare(command: Record<string, any>, expected?: any, signal?: AbortSignal) {
      checkRevision(expected);
      return mutate(structuredClone(command), {planOnly:true,signal});
    },
    cancel(token: any) {
      if (!pending || token !== pending.token) return false;
      pending = undefined;
      return true;
    },
    commit(token: any, {approved=false}={}) {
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
      checkRevision({id:sessionId,generation});
      if (!Number.isSafeInteger(offset) || offset<0 || !Number.isSafeInteger(limit) || limit<1 || limit>100)
        throw new RangeError('Invalid XLSX changes page');
      if (!['nodes','references','parts','imports','structural'].includes(section)) throw new RangeError('Invalid XLSX change section');
      const key={nodes:'changedNodeIds',references:'referenceChanges',parts:'changedParts',imports:'imports',structural:'structuralChanges'}[section]!;
      const items=(publication.result as Record<string, any>)[key] ?? [];
      const page=structuredClone(items.slice(offset,offset+limit));
      if(section==='references' && ['undo','rollback'].includes(publication.direction)) {
        for (const item of page) [item.before,item.after]=[item.after,item.before];
      }
      return {generation,direction:publication.direction,section,offset,total:items.length,items:page,
        ...(offset+limit<items.length && {nextOffset:offset+limit})};
    },
    apply(command: Record<string, any>, expected?: Record<string, any>, signal?: AbortSignal) {
      checkRevision(expected);
      const input = structuredClone(command);
      if (pending && input.validationApproval?.plan===pending.token &&
          validationFingerprint(input as Parameters<typeof validationFingerprint>[0])===validationFingerprint(pending.command) &&
          input.revisionIdentity===undefined && pending.command.revisionIdentity===undefined) {
        return mutate(input,{candidate:pending,approved:true,signal});
      }
      if (input.validationApproval?.plan && input.revisionIdentity===undefined)
        throw Object.assign(new Error('The spreadsheet changed before the data validation warning was accepted'),{code:'XLSX_STALE_PLAN'});
      return mutate(input,{signal});
    },
    replay(input: any) {
      const command = structuredClone(input);
      if (command.kind !== replayWithIdentities) return mutate(command,{replaying:true});
      if (!Number.isInteger(command.ceiling) || command.ceiling < 0 || command.ceiling > maximumXlsxSheetId
          || typeof command.command?.kind !== 'string'
          || command.objectSeed !== undefined && !validXlsxObjectSeed(command.objectSeed)) {
        throw new Error('XLSX identity history is invalid');
      }
      return mutate(command.command, { savedSheetIdCeiling: command.ceiling, savedObjectSeed: command.objectSeed,replaying:true });
    },
    applyDerived: (command: Record<string, any>) => mutate(structuredClone(command), { derived: true }),
    undo() {
      if (cursor === 0) return false;
      restore(history[cursor - 1]!.before);
      cursor -= 1;
      validationGeneration += 1;
      publish(history[cursor]!.result,'undo');
      record('undo','local',summarizeXlsxChange(history[cursor]!.result));
      return true;
    },
    redo() {
      if (cursor >= history.length) return false;
      restore(history[cursor]!.after);
      cursor += 1;
      validationGeneration += 1;
      publish(history[cursor-1]!.result,'redo');
      record('redo','local',summarizeXlsxChange(history[cursor-1]!.result));
      return true;
    },
    compile(request: Record<string, any>={}) {
      if (!request || typeof request!=='object' || Array.isArray(request) ||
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
    serializeForSave(password: string,signal: AbortSignal) {
      if (password !== undefined) return session.serializeEncrypted({password,purpose:'save',signal});
      if (encryptedSource) throw new Error('Encrypted workbooks require an output password');
      return serializePackage({purpose:'save',signal});
    },
    serialize() {
      checkRevision();
      if (encryptedSource) throw new Error('This session came from an encrypted source; use serializeEncrypted to avoid exposing plaintext');
      return serializePackage();
    },
    save() {
      if (encryptedSource) throw new Error('This session came from an encrypted source; use saveEncrypted to avoid silently writing plaintext');
      const output = serializePackage({purpose:'save'});
      acceptSaved(session.outputReceipt()!);
      return output;
    },
    serializeEncrypted(encryptionOptions: Record<string, any> = {}) {
      const {purpose,signal,...encryption}=encryptionOptions;
      const previous=saveCandidate;
      const input=serializePackage({purpose,signal});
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
    saveEncrypted(encryptionOptions: Record<string, any> = {}) {
      const output = session.serializeEncrypted({...encryptionOptions,purpose:'save'});
      acceptSaved(session.outputReceipt()!);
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
    exportDelimited(request: Record<string, any>) {
      checkRevision(request.expected);
      if (encryptedSource) throw new Error('Explicitly decrypt the workbook before exporting text');
      const revision=state();
      const output=exportDelimited(documentAst,request as Parameters<typeof exportDelimited>[1]);
      request.signal?.throwIfAborted();
      checkRevision(revision);
      return {...output,revision};
    },
    recoverRange(request: Record<string, any>) {
      checkRevision(request.expected);
      if (encryptedSource) throw new Error('Explicitly decrypt the workbook before recovery');
      const output=readXlsxRangeSharing(documentAst,{sheet:request.sheetId,range:request.range,action:'export'},createEmptyXlsxDocumentSession);
      const losses=[
        {kind:'selection-only',sheet:output.sheet,range:output.reference},
        {kind:'values-and-formats',detail:'Only values, supported formatting and column widths are copied. Formulas are not live.'},
        {kind:'excluded',detail:'Drawings, links, relationships, names, reviews, protections and unknown extensions are excluded.'},
        ...documentAst.parseDiagnostics!.map(({partPath,message}: Record<string, any>)=>({kind:'unreadable',partPath,message})),
      ];
      return {name:'Recovered-'+output.name,bytes:Buffer.from(output.base64!,'base64'),
        fidelity:'partial',losses,revision:state()};
    },
    readWorkbookPage(request: Parameters<typeof readXlsxWorkbookAstPage>[1] & {expected?:Parameters<typeof checkRevision>[0]}) {
      checkRevision(request.expected);
      return readXlsxWorkbookAstPage(liveWorkbook(), request);
    },
    async readWorkbookWindow(request: Record<string, any>,signal: AbortSignal) {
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
    readWorkbookView(request: Record<string, any>): any {
      checkRevision(request.expected);
      if (request.view === 'workbook-relocation') {
        preflightSave();
        const before=options.formulaEnvironment?.documentPath;
        if(!before) return;
        const relocation=workbookRelocation(documentAst,before,request.destination);
        const initial=workbookRelocation(originalAst,before,request.destination);
        const history=relocatedCommands(request.history,before,request.destination);
        if (!relocation.length && !initial.length && history===request.history) return;
        if (encryptedSource || documentAst.source.signatureParts.length)
          throw new Error('带相对链接的加密或签名工作簿需要另存到原目录');
        const {bytes}=compileSnapshot({relocation},true,true);
        const baseline=initial.length ? compileXlsxArchive(Object.freeze({...originalAst,relocation:initial}) as Parameters<typeof compileXlsxArchive>[0],
          originalEntries,options,{mode:'incremental',preserveCompatibility}) : undefined;
        return {bytes,baseline,history};
      }
      if (request.view === 'workbook-calculation-trial') {
        const revision=validationGeneration;
        const trial=calculateTrial(documentAst,request as Parameters<typeof calculateTrial>[1],request.signal);
        checkRevision({id:sessionId,generation:revision});
        return {...trial,generation:revision};
      }
      if (request.view === 'sheet-compressed-copy') return compressedCopy(request);
      if (request.view === 'blank-rows') {
        return {spans:blankRowPlan(documentAst.worksheets.get(request.sheet),request.range),
          expected:{id:sessionId,generation:validationGeneration}};
      }
      if (request.view === 'sheet-picture-source') {
        const item=worksheetPicture(documentAst,request as Parameters<typeof worksheetPicture>[1]);
        const bytes=sourceEntries.get(item.media!);
        if (xlsxImageIssue(bytes,item.mime)) throw new Error('图片资源不可用');
        return {id:item.id,name:item.name,mime:item.mime,base64:Buffer.from(bytes!).toString('base64')};
      }
      if (request.view === 'sheet-removable-objects') {
        return {items:removableObjects(documentAst,request as Parameters<typeof removableObjects>[1]),expected:{id:sessionId,generation:validationGeneration}};
      }
      if (request.view === 'sheet-organization') {
        const nextId = issuedSheetIdCeiling + 1;
        return {...worksheetOrganization(documentAst, request),nextSheetId:'workbook:sheet:'+nextId,
          expected:{id:sessionId,generation:validationGeneration}};
      }
      if(request.view==='print')request.signal?.throwIfAborted();
      if(request.view==='grid' && documentAst.preview.deferred) withPreview(documentAst);
      if (request.view==='selection-summary' && (documentAst.preview.deferred || request.windowed===true)) {
        if (request.windowRows!==undefined && (!Number.isSafeInteger(request.windowRows) ||
          request.windowRows<1 || request.windowRows>2048 || request.windowed!==true))
          throw new RangeError('Selection window must contain between 1 and 2048 rows');
        request.signal?.throwIfAborted();
        if(request.nextRow!=null && !request.expected) throw new TypeError('Selection continuation requires a revision');
        const live=liveWorkbook();
        const page=live.preview.deferred ? semanticSummary(live,request) : readWorkbookView(live,request,options.layoutMetrics,
          live===documentAst ? options.formulaEnvironment ?? {documentPath:filePath} : feedEnvironment(rtd));
        return {...page as Record<string, unknown>,expected:{id:sessionId,generation:validationGeneration,environmentRevision}};
      }
      if (request.view === 'xlsx-agent-ast') {
        const selector=request.selector;
        if(request.pinAst || selector?.maxBytes!==undefined) {
          const {maxBytes,...inner}=selector??{};
          if(maxBytes!==undefined&&(!Number.isSafeInteger(maxBytes)||maxBytes<1024||maxBytes>1048576))
            throw new RangeError('Invalid XLSX page byte budget');
          const view=session.readWorkbookView({...request,pinAst:false,selector:inner});
          if(maxBytes!==undefined && Buffer.byteLength(JSON.stringify(view.xlsx))>maxBytes)
            throw Object.assign(new RangeError('本页超出字节预算，请减少 limit 或缩小范围'),{code:'XLSX_READ_BUDGET'});
          // Same-value recalculation only changes the calculation report.
          return request.pinAst ? {...view,astStamp:[sessionId,validationGeneration,readContext(),environmentRevision,providerRevision,
            selector?.scope==='calculation'?evaluationEpoch:0]}:view;
        }
        if(selector?.scope==='dependencies'){
          if(selector.cell!==undefined){
            const response=readXlsxAgentView(documentAst,{...selector,scope:'precedents'},options.formulaEnvironment);
            return {...response,xlsx:{...response.xlsx,scope:'dependencies'}};
          }
          return {kind:'xlsx.ast-selection',xlsx:sheetDependencies(documentAst,selector,request.signal??options.signal)};
        }
        if(selector?.scope==='compatibility')
          return {kind:'xlsx.ast-selection',xlsx:compatibilityPage(documentAst,selector,request.signal??options.signal)};
        if(selector?.scope==='changeLog')
          return {kind:'xlsx.ast-selection',xlsx:publications.read(selector,validationGeneration)};
        if(selector?.scope==='calculation'){
          const {scope,sheetId,cell,...other}=selector;
          if(Object.keys(other).length || typeof sheetId!=='string'|| typeof cell!=='string' || !sheetAddress(cell))
            throw new TypeError('Invalid calculation selector');
          const view=(readXlsxAgentView(documentAst,{scope:'cell',sheetId,cell},options.formulaEnvironment).xlsx as { cell: any }).cell;
          const key=sheetId+'!'+view.reference;
          return {kind:'xlsx.ast-selection',xlsx:{scope,sheetId,cell:view.reference,generation:validationGeneration,
            evaluationEpoch,source:view.resultSource,issue:view.calculationIssue,
            ...verified?.summary, ...verified?.entry(key) ?? {execution:'unverified'}}};
        }
        if (['cell','search'].includes(request.selector?.scope) && request.selector.locator!==undefined) {
          const {locator,...selection}=request.selector;
          if(typeof locator!=='boolean') throw new TypeError('Invalid cell locator option');
          const view=readXlsxAgentView(documentAst,selection,options.formulaEnvironment);
          if(!locator)return view;
          const condition=(sheetId: string,cell: string)=>({sheetId,cell,locator:cellLocator(sheetId,cell)});
          const guards=selection.scope==='search'
            ? {items:view.xlsx.items?.map(hit=>{
                if (!hit || typeof hit!=='object' || !('sheetId' in hit) || typeof hit.sheetId!=='string'
                    || !('reference' in hit) || typeof hit.reference!=='string') throw new Error('Invalid XLSX search result');
                return {...hit,precondition:condition(hit.sheetId,hit.reference)};
              })}
            : {precondition:condition(selection.sheetId,(view.xlsx as { cell: Record<string, any> }).cell.reference)};
          return {...view,xlsx:{...view.xlsx,...guards,generation:validationGeneration}};
        }
        if (request.selector?.scope==='availability') {
          const {scope,commandKind,sheetId,parameters,...unexpected}=request.selector;
          if(Object.keys(unexpected).length || typeof commandKind!=='string' || commandKind.length>128 ||
            sheetId!==undefined && typeof sheetId!=='string') throw new TypeError('Invalid command availability selector');
          const entry=xlsxCommands.find(item=>item.kind===commandKind);
          const sheet=sheetId===undefined?undefined:documentAst.worksheets.get(sheetId);
          if(!entry?.agent || options.authorize&&!options.authorize(commandKind))
            return {kind:'xlsx.ast-selection',xlsx:{scope,commandKind,status:!entry?.agent?'unsupported':'forbidden',
              ...((entry as typeof entry & { reason: string })?.reason && {reason:(entry as typeof entry & { reason: string }).reason}),...(entry?.agent && {code:'XLSX_FORBIDDEN'})}};
          const signature=!!documentAst.source.signatureParts.length;
          const paged=[...documentAst.worksheets.values()].filter(s=>s.pages);
          const cells=paged.reduce((n,s)=>n+s.cells.length,0);
          const limit=options.maxPromotionCells??250000;
          if(parameters!==undefined && (!parameters || typeof parameters!=='object'||Array.isArray(parameters)||
            Object.keys(parameters).some(key=>!['cell','value','formula','range','content','startCell'].includes(key))||
            encodeCommand(parameters).byteLength>32768))throw new TypeError('Invalid preflight arguments');
          if(missing && (sheetId===undefined || sheet) && (!signature || commandKind==='document.removeDigitalSignatures'))
            return {kind:'xlsx.ast-selection',xlsx:{scope,commandKind,sheetId,status:'protected',code:missing.code,reason:missing.message}};
          const probe={...parameters,kind:commandKind,sheet:sheetId,sheetId};
          const required=parameters===undefined ? paged : gridExpansionPlan(documentAst,probe);
          const expansionCells=required.reduce((n,s)=>n+s.cells.length,0);
          const address=typeof parameters?.cell==='string' ? sheetAddress(parameters.cell) : undefined;
          const cellEdit=['sheet.setCell','sheet.setTypedCell'].includes(commandKind) && address && sheet;
          const checkBox=commandKind==='sheet.setCellCheckbox' && address && sheet;
          const final=commandKind!=='workbook.setFinal'&&workbookIsFinal(documentAst.workbook as Parameters<typeof workbookIsFinal>[0]);
          const restricted=documentAst.workbook.security?.protection?.lockStructure&&changesWorkbookStructure(commandKind)||
            protectedSheetCommand(sheet?.protection,commandKind)||
            checkBox&&sheet.protection?.sheet&&!sheet.cellPresentations?.get(parameters.cell.toUpperCase())?.resolvedStyle?.cellControl||
            (cellEdit||checkBox)&&!sheet.opaqueSource&&cellAccess(documentAst,sheet,{...address,reference:parameters.cell.toUpperCase()}).protectedCell;
          let invalid;
          const scalar = commandKind==='sheet.setCell' && parameters?.value!==undefined ||
            commandKind==='sheet.setTypedCell' && parameters?.content!==undefined;
          if (scalar && typeof parameters.cell==='string' && sheet && !final && !restricted && !signature && !sheet.opaqueSource) {
            try { validateScalarInput(documentAst,probe); }
            catch (e) { invalid=scalarFailure(e!,probe); }
          }
          const status=!entry?.agent?'unsupported':options.authorize&&!options.authorize(commandKind)?'forbidden':
            signature&&commandKind!=='document.removeDigitalSignatures'?'signed':
            sheetId!==undefined&&!sheet?'unknown-sheet':sheet?.opaqueSource?'unreadable':
            final?'final':invalid?'requires-command-check':restricted?'protected':
            expansionCells&&!['workbook.recalculate','sheet.recalculate','workbook.setCalculation'].includes(commandKind)
              ?expansionCells>limit?'limited':'may-expand':
              cellEdit && commandKind==='sheet.setCell' && parameters.value!==undefined && !parameters.formula
                && !sheet.mergedRanges?.length && !sheet.dataValidations?.length && !documentAst.workbook.advancedData?.pivotTables.some(table=>table.sourcePart===sheet.partPath) &&
                !(summaryCell(sheet.cells,address) as { formulaMembership?: any })?.formulaMembership ? 'available' : 'requires-command-check';
          return {kind:'xlsx.ast-selection',xlsx:{scope,commandKind,sheetId,...(!request.savedRead && {generation:validationGeneration}),
            status,...invalid,loadMode:sheet?.pages?'paged':cells?'mixed':'full',pagedCells:cells,expansionCells,limit,
            ...(status==='limited'&&{code:'XLSX_GRID_NEEDS_FULL_LOAD',alternative:'Use a local scalar edit or reopen with a higher expansion budget.'}),
            ...(status==='forbidden'&&{code:'XLSX_FORBIDDEN'}),...(status==='protected'&&{code:'XLSX_PROTECTED'}),
            ...(status==='signed'&&{code:'XLSX_SIGNED'}),
            ...(status==='final'&&{code:'XLSX_FINAL'}),
            ...(!request.savedRead && !invalid && cellEdit && !['forbidden','protected','signed','final','unreadable'].includes(status) &&
              {precondition:{sheetId,cell:parameters.cell,locator:cellLocator(sheetId,parameters.cell)}}),
            ...((entry as typeof entry & { reason: string })?.reason&&{reason:(entry as typeof entry & { reason: string }).reason})}};
        }
        if (request.selector?.scope==='changes') {
          const {scope,offset,limit,section,...other}=request.selector;
          if (Object.keys(other).length || section!==undefined&&!['nodes','parts','references','imports','structural'].includes(section))
            throw new TypeError('Invalid changes selector');
          return {kind:'xlsx.ast-selection',xlsx:{scope,...session.changes({generation:validationGeneration,offset,limit,section})}};
        }
        const view=readXlsxAgentView(documentAst, request.selector, options.formulaEnvironment);
        if (request.selector?.scope==='diagnostics' && options.layoutMetrics?.substitutions)
          return {...view,xlsx:{...view.xlsx,fontSubstitutions:session.layoutDiagnostics().slice(0,32)}};
        return view;
      }
      if (request.view === 'selection-smart-fill') {
        // After dragging the fill handle, the destination is already populated.
        // Infer from the seed and blanks of the same replaceable gesture.
        const gesture=request.fillInteraction;
        const prior=gesture===undefined?undefined:replaceableInteraction({xlsxInteraction:{id:gesture,replace:true}});
        const plan=planXlsxSmartFill(prior?.before.ast??documentAst,request,cellLocator) as ReturnType<typeof planXlsxSmartFill> & Partial<{ command: any }>;
        if(prior&&plan.command)plan.command.xlsxInteraction={id:gesture,replace:true};
        return plan;
      }
      if (request.view === 'selection-reference') return readXlsxAgentSelection(documentAst, request, options.formulaEnvironment);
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
        const drawing = documentAst.worksheets.get(request.sheet)?.drawings?.find(item=>item.id===request.drawingId && item.kind==='attachment');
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
        return withSourceView((entries: Map<string, Uint8Array>)=>exportXlsxWorksheetCopy(entries,documentAst,request.sheet,request.peers));
      }
      if (request.view === 'shareRange') return readXlsxRangeSharing(documentAst,request,createEmptyXlsxDocumentSession);
      if (request.view === 'surveyIntake') return readXlsxSurveyIntake(documentAst,request);
      if (request.view === 'textConnectionImport') return planTextConnectionImport(documentAst.workbook as Parameters<typeof planTextConnectionImport>[0],request as Parameters<typeof planTextConnectionImport>[1]);
      if (request.view === 'xmlMap') return withSourceView(entries=>readXlsxXmlMap(entries,documentAst,request));
      if (request.view === 'foreign-clipboard') return { content: readForeignClipboardSource(documentAst,request,options.formulaEnvironment) };
      if (request.view === 'foreign-paste') return planForeignClipboardPaste(documentAst.workbook.properties.dateSystem,request,
        typeof request.sheet==='string' ? documentAst.worksheets.get(request.sheet) : undefined);
      if (['textToColumns', 'delimitedTarget', 'duplicateRows', 'duplicateCells'].includes(request.view)) return readXlsxDataTool(documentAst, request, options.formulaEnvironment);
      if (['categorizedSubtotal', 'consolidateRanges', 'cleanupPreview'].includes(request.view)) return readXlsxAnalysisTool(documentAst,request,options.formulaEnvironment);
      if (request.view === 'pivotSource' || request.view === 'pivotPlan') return readXlsxPivotTool(documentAst,request);
      if (request.view === 'pivotRevision') return readXlsxPivotRevision(documentAst,request);
      if (request.view === 'pivotFieldFilter') return readXlsxPivotFieldFilter(documentAst,request);
      if (request.view === 'pivotSlicerOptions') return readXlsxPivotSlicerOptions(documentAst,request);
      if (request.view === 'protection-verifier') {
        const {sheetId=null,unlock,salt,digest}=request;
        if(typeof salt!=='string'||typeof digest!=='string'||Buffer.from(digest,'base64').length!==64
          || Buffer.from(salt,'base64').length!==16) throw new Error('无效的保护参数');
        const prior=sheetId===null ? documentAst.workbook.security.protection.workbookVerifier
          : documentAst.worksheets.get(sheetId)?.protection?.verifier;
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
      if (request.view === 'recordForm') return readXlsxRecordForm(documentAst,request);
      if (request.view === 'selection-remove')return selectionRemovalPlan(documentAst,request,options.formulaEnvironment);
      if (request.view === 'validationOptions') return readXlsxValidationOptions(documentAst, request, options);
      if (request.view === 'validateInput') {
        const command = request.command;
        const base = replaceableInteraction(command)?.before ?? snapshot();
        const commands = command.kind === 'document.batch' ? validateDocumentBatch(command) : [command];
        // A cell write can depend on a preceding addition, move or rename.
        // Validate the full ordered transaction on the same reserved sheet IDs.
        const preview = commands.some((item: Record<string, any>) => validationPreviewCommands.has(item.kind));
        if (preview && !command.revisionIdentity && !command.validationApproval) {
          const plan=session.prepare(command);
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
        live === documentAst ? options.formulaEnvironment ?? { documentPath: filePath } : feedEnvironment(rtd),
        displayWindow,[validationGeneration,environmentRevision,providerRevision]) as Record<string, any> | undefined;
      if(request.view==='print'||request.view==='camera'){
        request.signal?.throwIfAborted();
        checkRevision(request.expected);
        if(view!==live)printCache={source:live,view};
      }
      if(request.view==='grid' && projected!.rows) {
        const sheet=live.worksheets.get(request.sheet);
        if(sheet) {
          return {...projected,rows:projected!.rows.map((row: Record<string, any>)=>({...row,cells:row.cells.map((c: Record<string, any>)=>{
            if(!c.formula) return c;
            const source=summaryCell(sheet.cells,c as Parameters<typeof summaryCell>[1]);
            if(!source)return c;
            const manual=live.workbook.calculation?.mode==='manual' && live.workbook.calculation.calculationCompleted===false;
            const issues=cellFormulaRisks((source as typeof source & { formula: Record<string, any> }).formula?.text,projected!.window?.functions);
            return {...c,...(manual&&!c.calculationIssue&&calculationStatus(live,sheet,source as Parameters<typeof calculationStatus>[2],options.formulaEnvironment)),
              ...(issues?.length&&{compatibility:issues})};
          })}))};
        }
      }
      return projected;
    },
    async validateSchema(request: Record<string, any>, signal: AbortSignal) {
      const { validateOoxmlSchema } = await import('@mokrew/document/opc/ooxml/schemaValidation');
      signal?.throwIfAborted();
      const entries = materializedEntries();
      const { contentTypes } = parseOoxmlPackageModel(entries);
      const paths = request.part === undefined ? [...entries.keys()] : [request.part];
      if (request.part !== undefined && (typeof request.part !== 'string' || !entries.has(request.part))) {
        throw new Error('当前工作簿中没有此 XML 部件');
      }
      const parts = paths.map(path => ({ path, contentType: ooxmlContentTypeForPart(contentTypes, path) }));
      return validateOoxmlSchema(entries, parts, documentAst.workbook.conformance, signal);
    },
    inspectPackage(request: Record<string, unknown>, signal: AbortSignal) {
      if(request.view==='workbook-package'&&request.section==='thumbnail'){
        checkRevision();
        signal?.throwIfAborted();
        return xlsxThumbnail(sourceEntries,documentAst.workbook.extensions?.media,request.source??'');
      }
      if (packageSnapshot?.ast !== documentAst || packageSnapshot.source !== sourceEntries) {
        packageSnapshot = { ast: documentAst, source: sourceEntries, entries: materializedEntries() };
      }
      return request.view === 'workbook-compatibility' ? compatibilityInspection(packageSnapshot.entries, request, signal)
        : packageInspection(packageSnapshot.entries, state().dirty, request, documentAst, signal);
    },
    auditWorkbook(request: Record<string, any>) {
      return auditXlsxWorkbook(materializedEntries(), request);
    },
    rowStatus(sheetId: string,row: number) {
      checkRevision();
      if (!Number.isInteger(row) || row<1 || row>1048576) throw new RangeError('Invalid worksheet row');
      const sheet=documentAst.worksheets.get(sheetId);
      if (!sheet) return {state:'unsupported'};
      if (sheet.opaqueSource) {
        const problem=documentAst.parseDiagnostics!.find((item: Record<string, any>)=>item.partPath===sheet.partPath);
        return {state:problem?'failed':'unsupported',partPath:sheet.partPath,...(problem && {reason:problem.message})};
      }
      if (sheet.pages) return {state:sheet.pages.rowStatus(row)};
      return {state:sheet.cells.some((c: Record<string, any>)=>c.row===row)?'loaded':'empty'};
    },
    resourceStatus(partPath: string) {
      checkRevision();
      const path=normalizePartPath(partPath);
      if (!path || !sourceEntries.has(path)) return {state:'missing'};
      return ooxmlResourceStatus(sourceEntries,path) ?? {state:documentAst.source.xmlParts.has(path)?'xml':'loaded'};
    },
    readPart(partPath: string) {
      const normalized = normalizePartPath(partPath);
      if (!normalized) throw new Error(`Invalid OOXML part path: ${partPath}`);
      const bytes = ooxmlResourceStatus(sourceEntries,normalized) && !documentAst.source.xmlParts.has(normalized)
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
      handles = new Map();
      expiredHandles.clear();
      verified=observationConflict=undefined;
      publications.clear();
      audit.length = 0;
      originalAst = undefined!;
      originalEntries = undefined!;
      originalBytes = undefined;
      physicalEntries = undefined!;
      preserveCompatibility = undefined!;
      packageInspection = undefined!;
      compatibilityInspection = undefined!;
      retainedParts.clear();
      historyOffset = 0;
      historyBytes = 0;
      budget.reset();
      sourceEntries = new Map();
      packageSnapshot = undefined;
      rtd = undefined;
      rtdConnection = undefined;
      rtdProjection = undefined;
      publication = {direction:'closed',result:{}};
      printCache = undefined;
      pendingCalculation = saveCandidate = receipt = savedParts = undefined;
      documentAst = undefined!;
      history = [];
      cursor = 0;
      cleanCursor = 0;
      recentCell = undefined;
    },
  };
  return Object.freeze(session);
}

export async function createXlsxDocumentSessionWithPassword(filePath: string, input: Uint8Array, options: Record<string, any> = {}) {
  const { password, maxDecryptedBytes, maxEncryptedBytes, maxSpinCount, cryptography = officeCryptography, ...rest } = options;
  const decrypted = await decryptOfficeOpenXmlPackage(input, {
    password,
    cryptography,
    ...(maxDecryptedBytes === undefined ? {} : { maxDecryptedBytes }),
    ...(maxEncryptedBytes === undefined ? {} : { maxEncryptedBytes }),
    ...(maxSpinCount === undefined ? {} : { maxSpinCount }),
  });
  return createXlsxDocumentSession(filePath, decrypted, { ...rest, cryptography, encryptedSource: true });
}
