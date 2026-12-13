// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/session.mjs
import { serialize as encodeCommand } from 'node:v8';
import { createBlankXlsxParts } from '../../blank.js';
import { exportDelimited } from './render/delimited.js';
import { ooxmlResourceStatus } from '@mokrew/document/opc/opc/package';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { nextDocumentGuid } from '@mokrew/document/opc/opc/documentIdentifier';
import { ooxmlContentTypeForPart, parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { decryptOfficeOpenXmlPackage, encryptOfficeOpenXmlPackage } from '@mokrew/document/opc/ooxml/encryption';
import { normalizePartPath } from '@mokrew/document/opc/projection/pathUtils';
import { checkXlsxProtocol, summarizeXlsxChange, xlsxCommands, xlsxProtocol } from './ast/contract.js';
import { lookupCell } from './editor/handles.js';
import { openXlsxPackage } from './parser/package.js';
import { applyXlsxTransaction, validateDocumentBatch, validationFingerprint } from './editor/transaction.js';
import { parseXlsxWorkbookAst } from './parser/workbook.js';
import { materializeXlsxWorkbookAst } from './compiler/workbook.js';
import { compileXlsxArchive, xlsxCompileReport } from './compiler/package.js';
import { projectXlsxWorkbookAst, readXlsxWorkbookAstPage } from './render/workbookProjection.js';
import { exposeXlsxSnapshot } from './ast/workbookAst.js';
import { readWorkbookView } from './render/workbenchProjection.js';
import { readXlsxAgentSelection, readXlsxAgentView } from './ast/agentView.js';
import { readXlsxRangeSharing } from './ast/shareRange.js';
import { readXlsxSurveyIntake } from './editor/surveyIntake.js';
import { readXlsxXmlMap } from './spreadsheet/xmlMappedFields.js';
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
import { readXlsxValidationOptions } from './ast/validationView.js';
import { readOfficeFileAttachment } from '@mokrew/document/opc/ooxml/embeddedFile';

const officeCryptography = { createCipheriv, createDecipheriv, createHash, createHmac, timingSafeEqual };
const officeEntropy = { bytes: randomBytes };
const replayWithIdentities = 'xlsx.internal.replayWithSheetIdCeiling';
const validationPreviewCommands = new Set([
  'sheet.setCell','sheet.setRange','sheet.setTypedCell','sheet.setRangeStyle','sheet.autoSumSelection','sheet.copyCell',
  'sheet.moveCell','sheet.copyRange','sheet.moveRange','sheet.appendRecord','sheet.categorizedSubtotal','sheet.consolidateRanges','sheet.createPivotTable',
]);

export function createXlsxDocumentSession(filePath, input, options = {}) {
  return openSession(filePath,Buffer.from(input),options);
}

export function createEmptyXlsxDocumentSession(filePath='Book1.xlsx',options={}) {
  return openSession(filePath,undefined,options);
}

function openSession(filePath,originalBytes,options) {
  if (documentFormat(filePath) !== 'xlsx') throw new Error('XLSX document session requires a SpreadsheetML package extension');
  options.signal?.throwIfAborted();
  let { entries: originalEntries, physicalEntries } = originalBytes
    ? openXlsxPackage(originalBytes,options.archiveLimits,options.signal,options.deferredResources ?? options.paged===true)
    : {entries:createBlankXlsxParts(),physicalEntries:[]};
  let packageInspection = workbookPackageInspection(physicalEntries);
  let compatibilityInspection = workbookCompatibilityInspection();
  let preserveCompatibility = retainWorkbookCompatibilityLexicals(originalEntries);
  let packageSnapshot;
  let sourceEntries = originalEntries;
  let documentAst = parseXlsxWorkbookAst(sourceEntries, filePath, options);
  let originalAst = documentAst;
  let handles = new Map();
  let pending;
  const audit = [];
  const historyLimit = options.historyLimit ?? Infinity;
  if (historyLimit !== Infinity && (!Number.isSafeInteger(historyLimit) || historyLimit < 1)) throw new RangeError('Invalid XLSX history limit');
  const byteLimit = options.historyByteLimit ?? Infinity;
  if (byteLimit !== Infinity && (!Number.isSafeInteger(byteLimit) || byteLimit < 1)) throw new RangeError('Invalid XLSX history byte limit');
  let historyBytes = 0;
  // The budget measures the actual binary encoding of replay inputs, including
  // image buffers. AST nodes are structurally shared and not charged per snapshot.
  const discardRedo = () => {
    while (history.length > cursor) historyBytes -= history.pop().bytes;
  };
  let historyOffset = 0;
  const retainedParts = new Set();
  const record = (kind,actor,summary,approved=false) => {
    audit.push(Object.freeze({kind,sessionId,generation:validationGeneration,actor,approved,
      time:new Date().toISOString(),parts:summary?.partCount ?? 0,nodes:summary?.nodeCount ?? 0}));
    if (audit.length > 1024) audit.shift();
  };
  let issuedSheetIdCeiling = xlsxWorkbookSheetIdCeiling(documentAst);
  let history = [];
  let cursor = 0;
  let cleanCursor = 0;
  let validationGeneration = 0;
  const approvalKey = randomBytes(32);
  const approvalProof = command => createHmac('sha256',approvalKey)
    .update(String(validationGeneration)).update(':').update(validationFingerprint(command)).digest('base64url');
  let encryptedSource = options.encryptedSource === true;
  const sessionId = `xlsx:${nextDocumentGuid()}`;
  const sourceDigest = originalBytes && sha256Hex(originalBytes);
  const withPreview = ast => {
    if (!ast.preview.deferred) return ast;
    throw Object.assign(new Error('XLSX preview was disabled for this session. Use readWorkbookPage or an AST query.'),
      {code:'XLSX_PREVIEW_DISABLED'});
  };

  let recentCell;
  let rtd;
  let rtdConnection;
  let rtdProjection;
  const feedEnvironment = reader => ({ documentPath: filePath, ...options.formulaEnvironment, rtd: reader });
  const calculateFeed = (ast, reader) => recalculateXlsxAst(ast, { references: xlsxRtdReferences(ast) },
    { ...options, formulaEnvironment: feedEnvironment(reader) });
  const liveWorkbook = () => {
    if (!rtd || documentAst.workbook.calculation?.mode === 'manual') return documentAst;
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
  const materializedEntries = () => preserveCompatibility(materializeXlsxWorkbookAst(documentAst, sourceEntries, options));
  const restore = (value) => {
    documentAst = value.ast;
    sourceEntries = value.sourceEntries;
    recentCell = value.recentCell;
    handles = value.handles ?? new Map();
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
    nativeAst: true,
    legacyFallbackCount: 0,
  });
  const serializableAst = () => cursor === cleanCursor || documentAst.source.signatureParts.length
    ? documentAst : reserveXlsxWorkbookSheetIds(documentAst, issuedSheetIdCeiling);
  const serializePackage = () => {
    const ast = serializableAst();
    if (originalBytes && ast === originalAst && sourceEntries === originalEntries) return Buffer.from(originalBytes);
    return compileXlsxArchive(ast, sourceEntries, options, { preserveCompatibility });
  };
  const checkRevision = expected => {
    if (!documentAst) throw Object.assign(new Error('XLSX document session is closed'),{code:'XLSX_CLOSED'});
    options.signal?.throwIfAborted();
    if (expected && (expected.id !== sessionId || expected.generation !== validationGeneration)) {
      throw Object.assign(new Error('工作簿版本已更改，请重新读取'),{code:'XLSX_STALE_REVISION',currentGeneration:validationGeneration});
    }
  };
  const acceptSaved = expected => {
    if (expected?.id) checkRevision(expected);
    pending = undefined;
    const ast = serializableAst();
    if (ast !== documentAst) {
      documentAst = ast;
      updateHistorySnapshot();
    }
    cleanCursor = cursor;
  };
  function replaceableInteraction(command) {
    const interaction = command.xlsxInteraction;
    if (interaction?.replace !== true) return;
    const previous = history[cursor - 1];
    if (!previous || cursor !== history.length || cursor === cleanCursor || typeof interaction.id !== 'string'
        || previous.command.xlsxInteraction?.id !== interaction.id) {
      throw new Error('工作簿已更改，请重新填充或粘贴。');
    }
    return previous;
  }
  const mutate = (command, { derived = false, savedSheetIdCeiling = 0, savedObjectSeed, replaying = false, planOnly = false, candidate, actor = 'local', approved = false } = {}) => {
    checkRevision();
    checkXlsxProtocol(command);
    const generation = validationGeneration;
    if (command.kind !== 'document.removeDigitalSignatures' && documentAst.source.signatureParts.length > 0) {
      throw new Error('This OOXML package is digitally signed and is read-only until its signatures are explicitly removed');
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
    const transaction = candidate?.transaction ?? applyXlsxTransaction({
      ...before, ast: baseAst,
    }, command, { filePath, options, validationGeneration, calculateFeed, allocateObjectIdentity: objectIdentities.allocate,
      replaying, planValidation:planOnly });
    checkRevision({id:sessionId,generation});
    const { working, result: change, validationIssues } = transaction;
    if (planOnly) {
      const token = randomBytes(24).toString('base64url');
      if (validationIssues.some(item=>item.code==='XLSX_MERGE_CONFIRMATION')) {
        for (const action of command.kind==='document.batch' ? command.commands : [command])
          if (action.kind==='sheet.mergeCells') action.discardCoveredContent=true;
      }
      pending = { token, command, generation, objectIdentities, transaction, actor };
      return Object.freeze({token,generation,revision:historyOffset+cursor,
        status:validationIssues.some(item=>item.severity==='stop') ? 'blocked' : validationIssues.length ? 'confirmation' : change.changed ? 'ready':'unchanged',
        summary:summarizeXlsxChange(change),
        issues:structuredClone(validationIssues.slice(0,32)),issueCount:validationIssues.length,
        blocked:validationIssues.some(issue=>issue.severity === 'stop')});
    }
    if (candidate) {
      const stop = validationIssues.find(issue=>issue.severity==='stop');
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
      if (replacement) {
        restore(before);
        validationGeneration += 1;
        cursor -= 1;
        discardRedo();
        return Object.freeze({ changed:true, changedParts:replacement.result.changedParts,
          status:'success',generation:validationGeneration,revision:historyOffset+cursor,replacedLast:true,removedLast:true });
      }
      return Object.freeze({ changed: false, status:'unchanged',generation:validationGeneration,changedParts: Object.freeze([]), revision: historyOffset+cursor, summary:summarizeXlsxChange(change),
        ...(derived ? { rollback: () => undefined } : {}) });
    }
    documentAst = working.ast;
    issuedSheetIdCeiling = Math.max(ceiling, xlsxWorkbookSheetIdCeiling(documentAst));
    validationGeneration += 1;
    sourceEntries = working.sourceEntries;
    recentCell = working.recentCell;
    handles = working.handles ?? handles;
    const result = baseAst === before.ast ? change : Object.freeze({
      ...change,
      changedParts: Object.freeze([...new Set([...change.changedParts, baseAst.source.workbookPart])].sort()),
    });
    if (!derived) {
      let stored = command;
      if (replacement) {
        stored = {...command,xlsxInteraction:{id:command.xlsxInteraction.id}};
        if (approval) stored.validationApproval = {...approval,command:validationFingerprint(stored)};
        historyBytes -= history[cursor - 1].bytes;
        history[cursor - 1] = Object.freeze({ before,after:snapshot(),command:stored,result,bytes:commandBytes });
      } else {
        if (cleanCursor > cursor) cleanCursor = -1;
        discardRedo();
        history.push(Object.freeze({ before, after: snapshot(), command, result, bytes:commandBytes }));
        cursor += 1;
      }
      historyBytes += commandBytes;
      while (history.length > historyLimit || historyBytes > byteLimit) {
        const expired = history.shift();
        historyBytes -= expired.bytes;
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
    let active = true;
    return Object.freeze({
      ...result,
      revision: cursor,
      rollback() {
        if (!active) return;
        active = false;
        restore(before);
        validationGeneration += 1;
        history = historyBefore;
      },
    });
  };

  const session = {
    state,
    visibleWorksheetCount: () => documentAst.workbook.sheets.filter(sheet =>
      sheet.kind === 'worksheet' && !['hidden','veryHidden'].includes(sheet.state)).length,
    ast: () => exposeXlsxSnapshot(documentAst),
    capabilities() {
      return { ...xlsxProtocol, commands:xlsxCommands };
    },
    observeCell(sheetId,cell) {
      checkRevision();
      const address = Object.freeze({sheetId,cell});
      if (!lookupCell(documentAst,address)) throw Object.assign(new Error('Missing XLSX cell'),{code:'XLSX_MISSING_CELL'});
      for (const [id,prior] of handles) if (sheetId === prior.sheetId && cell === prior.cell) return id;
      if (handles.size >= 4096) throw new RangeError('XLSX observed cell limit exceeded');
      const handle = nextDocumentGuid();
      handles = new Map(handles).set(handle,address);
      pending = undefined;
      updateHistorySnapshot();
      return handle;
    },
    resolveCell(handle) {
      checkRevision();
      const address = handles.get(handle);
      return address && { ...address,generation:validationGeneration };
    },
    prepare(command, expected) {
      checkRevision(expected);
      return mutate(structuredClone(command), {planOnly:true});
    },
    cancel(token) {
      if (!pending || token !== pending.token) return false;
      pending = undefined;
      return true;
    },
    commit(token, {approved=false}={}) {
      checkRevision();
      if (!pending || token !== pending.token || pending.generation !== validationGeneration)
        throw Object.assign(new Error('XLSX edit plan has expired'),{code:'XLSX_STALE_PLAN'});
      return mutate(pending.command,{candidate:pending,approved:approved === true,actor:pending.actor});
    },
    layoutDiagnostics() {
      return structuredClone(options.layoutMetrics?.substitutions?.() ?? []);
    },
    historyInfo() {
      return Object.freeze({bytes:historyBytes,byteLimit,undo:cursor,redo:history.length-cursor,discarded:historyOffset});
    },
    auditTrail() {
      return audit.slice();
    },
    changes({generation,offset=0,limit=32,section='nodes'}={}) {
      checkRevision({id:sessionId,generation});
      if (!Number.isSafeInteger(offset) || offset<0 || !Number.isSafeInteger(limit) || limit<1 || limit>100)
        throw new RangeError('Invalid XLSX changes page');
      if (!['nodes','references','parts'].includes(section)) throw new RangeError('Invalid XLSX change section');
      const key={nodes:'changedNodeIds',references:'referenceChanges',parts:'changedParts'}[section];
      const items=history[cursor-1]?.result[key] ?? [];
      return {generation,offset,total:items.length,items:structuredClone(items.slice(offset,offset+limit))};
    },
    apply(command, expected) {
      checkRevision(expected);
      const input = structuredClone(command);
      if (pending && input.validationApproval?.plan===pending.token &&
          validationFingerprint(input)===validationFingerprint(pending.command) &&
          input.revisionIdentity===undefined && pending.command.revisionIdentity===undefined) {
        return mutate(input,{candidate:pending,approved:true});
      }
      if (input.validationApproval?.plan && input.revisionIdentity===undefined)
        throw Object.assign(new Error('The spreadsheet changed before the data validation warning was accepted'),{code:'XLSX_STALE_PLAN'});
      return mutate(input);
    },
    replay(input) {
      const command = structuredClone(input);
      if (command.kind !== replayWithIdentities) return mutate(command,{replaying:true});
      if (!Number.isInteger(command.ceiling) || command.ceiling < 0 || command.ceiling > maximumXlsxSheetId
          || typeof command.command?.kind !== 'string'
          || command.objectSeed !== undefined && !validXlsxObjectSeed(command.objectSeed)) {
        throw new Error('XLSX identity history is invalid');
      }
      return mutate(command.command, { savedSheetIdCeiling: command.ceiling, savedObjectSeed: command.objectSeed,replaying:true });
    },
    applyDerived: (command) => mutate(structuredClone(command), { derived: true }),
    undo() {
      if (cursor === 0) return false;
      restore(history[cursor - 1].before);
      cursor -= 1;
      validationGeneration += 1;
      record('undo','local',summarizeXlsxChange(history[cursor].result));
      return true;
    },
    redo() {
      if (cursor >= history.length) return false;
      restore(history[cursor].after);
      cursor += 1;
      validationGeneration += 1;
      record('redo','local',summarizeXlsxChange(history[cursor-1].result));
      return true;
    },
    compile({mode='incremental',strict=true}={}) {
      checkRevision();
      if (encryptedSource) throw new Error('Use serializeEncrypted for encrypted workbooks');
      if (!['incremental','full'].includes(mode)) throw new TypeError('Invalid XLSX compilation mode');
      const planned = new Set(retainedParts);
      for (let i=0; i<cursor; i++) for (const part of history[i].result.changedParts) planned.add(part);
      const ast = serializableAst();
      if (ast !== documentAst) planned.add(ast.source.workbookPart);
      let report;
      const inspect = output => {
        report = xlsxCompileReport(originalEntries,output,planned,mode);
        if (strict && mode === 'incremental' && report.unplanned.length)
          throw Object.assign(new Error('Unexpected XLSX part changes · '+report.unplanned.join(', ')),
            {code:'XLSX_UNPLANNED_PART',parts:report.unplanned});
      };
      if (originalBytes && mode === 'incremental' && ast === originalAst && sourceEntries === originalEntries) {
        inspect(originalEntries);
        return {bytes:Buffer.from(originalBytes),report,revision:state()};
      }
      const bytes = compileXlsxArchive(ast,sourceEntries,options,{mode,preserveCompatibility,inspect});
      return {bytes,report,revision:state()};
    },
    serialize() {
      checkRevision();
      if (encryptedSource) throw new Error('This session came from an encrypted source; use serializeEncrypted to avoid exposing plaintext');
      return serializePackage();
    },
    save() {
      if (encryptedSource) throw new Error('This session came from an encrypted source; use saveEncrypted to avoid silently writing plaintext');
      const output = serializePackage();
      acceptSaved();
      return output;
    },
    serializeEncrypted(encryptionOptions = {}) {
      return encryptOfficeOpenXmlPackage(serializePackage(), {
        ...encryptionOptions,
        cryptography: encryptionOptions.cryptography ?? options.cryptography ?? officeCryptography,
        entropy: encryptionOptions.entropy ?? options.entropy ?? officeEntropy,
      });
    },
    saveEncrypted(encryptionOptions = {}) {
      const output = session.serializeEncrypted(encryptionOptions);
      acceptSaved();
      encryptedSource = true;
      return output;
    },
    saveAs(targetPath) {
      if (extname(filePath).toLowerCase() !== extname(targetPath).toLowerCase()) throw new Error(`Cannot save XLSX session as ${targetPath}`);
      return session.save();
    },
    acceptSaved,
    preview(previewOptions = {}) {
      return projectXlsxWorkbookAst(withPreview(liveWorkbook()), filePath, previewOptions.resourceUrlBuilder);
    },
    exportDelimited(request) {
      checkRevision(request.expected);
      if (encryptedSource) throw new Error('Explicitly decrypt the workbook before exporting text');
      return {...exportDelimited(documentAst,request),revision:state()};
    },
    recoverRange(request) {
      checkRevision(request.expected);
      if (encryptedSource) throw new Error('Explicitly decrypt the workbook before recovery');
      const output=readXlsxRangeSharing(documentAst,{sheet:request.sheetId,range:request.range,action:'export'},createEmptyXlsxDocumentSession);
      const losses=[
        {kind:'selection-only',sheet:output.sheet,range:output.reference},
        {kind:'values-and-formats',detail:'Only values, supported formatting and column widths are copied. Formulas are not live.'},
        {kind:'excluded',detail:'Drawings, links, relationships, names, reviews, protections and unknown extensions are excluded.'},
        ...documentAst.parseDiagnostics.map(({partPath,message})=>({kind:'unreadable',partPath,message})),
      ];
      return {name:'Recovered-'+output.name,bytes:Buffer.from(output.base64,'base64'),
        fidelity:'partial',losses,revision:state()};
    },
    readWorkbookPage(request) {
      checkRevision(request.expected);
      return readXlsxWorkbookAstPage(liveWorkbook(), request);
    },
    async readWorkbookWindow(request,signal) {
      const pin={id:sessionId,generation:validationGeneration};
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
    readWorkbookView(request) {
      checkRevision(request.expected);
      if (request.view==='selection-summary' && request.windowed===true) {
        if(request.nextRow!=null && !request.expected) throw new TypeError('Selection continuation requires a revision');
        const live=liveWorkbook();
        const page=readWorkbookView(live,request,options.layoutMetrics,
          live===documentAst ? options.formulaEnvironment ?? {documentPath:filePath} : feedEnvironment(rtd));
        return {...page,expected:{id:sessionId,generation:validationGeneration}};
      }
      if (request.view === 'xlsx-agent-ast') {
        const view=readXlsxAgentView(documentAst, request.selector, options.formulaEnvironment);
        if (request.selector?.scope==='diagnostics' && options.layoutMetrics?.substitutions)
          return {...view,xlsx:{...view.xlsx,fontSubstitutions:session.layoutDiagnostics().slice(0,32)}};
        return view;
      }
      if (request.view === 'selection-reference') return readXlsxAgentSelection(documentAst, request, options.formulaEnvironment);
      if (request.view === 'rtd-feed') {
        if (typeof request.connection !== 'string' || !request.connection || request.connection.length > 64) throw new TypeError('Invalid real-time connection');
        if (request.payload === null && request.connection !== rtdConnection) return { connected: Boolean(rtd) };
        rtd = request.payload === null ? undefined : readXlsxRtdFeed(request.payload);
        rtdConnection = rtd ? request.connection : undefined;
        rtdProjection = undefined;
        return { connected: Boolean(rtd) };
      }
      if (request.view === 'worksheet-attachment') {
        const drawing = documentAst.worksheets.get(request.sheet)?.drawings.find(item=>item.id===request.drawingId && item.kind==='attachment');
        const bytes = drawing?.attachmentPartPath && materializedEntries().get(drawing.attachmentPartPath);
        const attachment = bytes && readOfficeFileAttachment(bytes);
        if(!attachment) throw new Error('The selected attachment is unavailable');
        return { name:attachment.name,base64:Buffer.from(attachment.bytes).toString('base64') };
      }
      if (request.view === 'sheet-copy-package') {
        if (encryptedSource) throw new Error('请先另存一份已解除加密的工作簿，再复制其中的工作表。');
        return exportXlsxWorksheetCopy(materializedEntries(),documentAst,request.sheet);
      }
      if (request.view === 'shareRange') return readXlsxRangeSharing(documentAst,request,createEmptyXlsxDocumentSession);
      if (request.view === 'surveyIntake') return readXlsxSurveyIntake(materializedEntries(),documentAst,request);
      if (request.view === 'xmlMap') return readXlsxXmlMap(materializedEntries(),documentAst,request);
      if (request.view === 'foreign-clipboard') return { content: readForeignClipboardSource(documentAst,request,options.formulaEnvironment) };
      if (request.view === 'foreign-paste') return planForeignClipboardPaste(documentAst.workbook.properties.dateSystem,request,
        typeof request.sheet==='string' ? documentAst.worksheets.get(request.sheet) : undefined);
      if (['textToColumns', 'duplicateRows', 'duplicateCells'].includes(request.view)) return readXlsxDataTool(documentAst, request);
      if (['categorizedSubtotal', 'consolidateRanges', 'cleanupPreview'].includes(request.view)) return readXlsxAnalysisTool(documentAst,request);
      if (request.view === 'pivotSource' || request.view === 'pivotPlan') return readXlsxPivotTool(documentAst,request);
      if (request.view === 'pivotRevision') return readXlsxPivotRevision(documentAst,request);
      if (request.view === 'pivotFieldFilter') return readXlsxPivotFieldFilter(documentAst,request);
      if (request.view === 'pivotSlicerOptions') return readXlsxPivotSlicerOptions(documentAst,request);
      if (request.view === 'recordForm') return readXlsxRecordForm(documentAst,request);
      if (request.view === 'validationOptions') return readXlsxValidationOptions(documentAst, request, options);
      if (request.view === 'validateInput') {
        const command = request.command;
        const base = replaceableInteraction(command)?.before ?? snapshot();
        const commands = command.kind === 'document.batch' ? validateDocumentBatch(command) : [command];
        const preview = commands.filter(item => validationPreviewCommands.has(item.kind));
        if (preview.length && preview.length===commands.length && !command.revisionIdentity && !command.validationApproval) {
          const plan=session.prepare(command);
          return {issues:structuredClone(pending.transaction.validationIssues),approval:{
            generation: validationGeneration, command:validationFingerprint(command), proof:approvalProof(command), plan:plan.token,
          }};
        }
        const issues = preview.length ? applyXlsxTransaction(base,{kind:'document.batch',commands:preview},{
          filePath,options,validationGeneration,calculateFeed,collectValidation:true,allocateObjectIdentity:xlsxObjectIdentityAllocation().allocate,
        }).validationIssues : [];
        return { issues, approval: { generation: validationGeneration, command: validationFingerprint(command), proof: approvalProof(command) } };
      }
      const live = liveWorkbook();
      return readWorkbookView(live, request, options.layoutMetrics,
        live === documentAst ? options.formulaEnvironment ?? { documentPath: filePath } : feedEnvironment(rtd));
    },
    async validateSchema(request, signal) {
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
    inspectPackage(request, signal) {
      if (packageSnapshot?.ast !== documentAst || packageSnapshot.source !== sourceEntries) {
        packageSnapshot = { ast: documentAst, source: sourceEntries, entries: materializedEntries() };
      }
      return request.view === 'workbook-compatibility' ? compatibilityInspection(packageSnapshot.entries, request, signal)
        : packageInspection(packageSnapshot.entries, state().dirty, request, documentAst, signal);
    },
    auditWorkbook(request) {
      return auditXlsxWorkbook(materializedEntries(), request);
    },
    rowStatus(sheetId,row) {
      checkRevision();
      if (!Number.isInteger(row) || row<1 || row>1048576) throw new RangeError('Invalid worksheet row');
      const sheet=documentAst.worksheets.get(sheetId);
      if (!sheet) return {state:'unsupported'};
      if (sheet.opaqueSource) {
        const problem=documentAst.parseDiagnostics.find(item=>item.partPath===sheet.partPath);
        return {state:problem?'failed':'unsupported',partPath:sheet.partPath,...(problem && {reason:problem.message})};
      }
      if (sheet.pages) return {state:sheet.pages.rowStatus(row)};
      return {state:sheet.cells.some(c=>c.row===row)?'loaded':'empty'};
    },
    resourceStatus(partPath) {
      checkRevision();
      const path=normalizePartPath(partPath);
      if (!path || !sourceEntries.has(path)) return {state:'missing'};
      return ooxmlResourceStatus(sourceEntries,path) ?? {state:documentAst.source.xmlParts.has(path)?'xml':'loaded'};
    },
    readPart(partPath) {
      const normalized = normalizePartPath(partPath);
      if (!normalized) throw new Error(`Invalid OOXML part path: ${partPath}`);
      const bytes = ooxmlResourceStatus(sourceEntries,normalized) && !documentAst.source.xmlParts.has(normalized)
        ? sourceEntries.get(normalized) : materializedEntries().get(normalized);
      if (!bytes) throw new Error(`OOXML part is missing: ${partPath}`);
      return Buffer.from(bytes);
    },
    readPreviewResource(resourceId) {
      const normalized = normalizePartPath(resourceId);
      if (!normalized || normalized !== resourceId) throw new Error(`Invalid OOXML preview resource path: ${resourceId}`);
      const resource = session.preview({ resourceUrlBuilder: () => '' }).resources[normalized];
      if (!resource) throw new Error(`OOXML preview resource was not found: ${resourceId}`);
      return Object.freeze({ bytes: session.readPart(normalized), mimeType: resource.mimeType });
    },
    entries: () => materializedEntries(),
    close() {
      approvalKey.fill(0);
      pending = undefined;
      handles = new Map();
      audit.length = 0;
      originalAst = undefined;
      originalEntries = undefined;
      originalBytes = undefined;
      physicalEntries = undefined;
      preserveCompatibility = undefined;
      packageInspection = undefined;
      compatibilityInspection = undefined;
      retainedParts.clear();
      historyOffset = 0;
      historyBytes = 0;
      sourceEntries = new Map();
      packageSnapshot = undefined;
      rtd = undefined;
      rtdConnection = undefined;
      rtdProjection = undefined;
      documentAst = undefined;
      history = [];
      cursor = 0;
      cleanCursor = 0;
      recentCell = undefined;
    },
  };
  return Object.freeze(session);
}

export async function createXlsxDocumentSessionWithPassword(filePath, input, options = {}) {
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
