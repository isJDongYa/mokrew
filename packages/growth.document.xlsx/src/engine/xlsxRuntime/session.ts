// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/session.mjs
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { nextDocumentGuid } from '@mokrew/document/opc/opc/documentIdentifier';
import { ooxmlContentTypeForPart, parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { decryptOfficeOpenXmlPackage, encryptOfficeOpenXmlPackage } from '@mokrew/document/opc/ooxml/encryption';
import { normalizePartPath } from '@mokrew/document/opc/projection/pathUtils';
import { openXlsxPackage } from './parser/package.js';
import { applyXlsxTransaction, validateDocumentBatch, validationFingerprint } from './editor/transaction.js';
import { parseXlsxWorkbookAst } from './parser/workbook.js';
import { materializeXlsxWorkbookAst } from './compiler/workbook.js';
import { compileXlsxArchive } from './compiler/package.js';
import { projectXlsxWorkbookAst, readXlsxWorkbookAstPage } from './render/workbookProjection.js';
import { readWorkbookView } from './render/workbenchProjection.js';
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
  if (documentFormat(filePath) !== 'xlsx') throw new Error('XLSX document session requires a SpreadsheetML package extension');
  const originalBytes = Buffer.from(input);
  const { entries: originalEntries, physicalEntries } = openXlsxPackage(originalBytes);
  const packageInspection = workbookPackageInspection(physicalEntries);
  const compatibilityInspection = workbookCompatibilityInspection();
  const preserveCompatibility = retainWorkbookCompatibilityLexicals(originalEntries);
  let packageSnapshot;
  let sourceEntries = originalEntries;
  let documentAst = parseXlsxWorkbookAst(sourceEntries, filePath, options);
  const originalAst = documentAst;
  let issuedSheetIdCeiling = xlsxWorkbookSheetIdCeiling(documentAst);
  let history = [];
  let cursor = 0;
  let cleanCursor = 0;
  let validationGeneration = 0;
  let encryptedSource = options.encryptedSource === true;
  const sessionId = `xlsx:${nextDocumentGuid()}`;
  const sourceDigest = sha256Hex(input);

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
  const snapshot = () => Object.freeze({ ast: documentAst, sourceEntries, recentCell });
  const updateHistorySnapshot = () => {
    if (history[cursor - 1]) history[cursor - 1] = Object.freeze({ ...history[cursor - 1], after: snapshot() });
    if (history[cursor]) history[cursor] = Object.freeze({ ...history[cursor], before: snapshot() });
  };
  const materializedEntries = () => preserveCompatibility(materializeXlsxWorkbookAst(documentAst, sourceEntries, options));
  const restore = (value) => {
    documentAst = value.ast;
    sourceEntries = value.sourceEntries;
    recentCell = value.recentCell;
  };
  const state = () => Object.freeze({
    id: sessionId,
    filePath,
    format: 'xlsx',
    sourceHash: sourceDigest,
    revision: cursor,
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
    if (ast === originalAst && sourceEntries === originalEntries) return originalBytes;
    return compileXlsxArchive(ast, sourceEntries, options, { preserveCompatibility });
  };
  const acceptSaved = () => {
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
  const mutate = (command, { derived = false, savedSheetIdCeiling = 0, savedObjectSeed, replaying = false } = {}) => {
    if (command.kind !== 'document.removeDigitalSignatures' && documentAst.source.signatureParts.length > 0) {
      throw new Error('This OOXML package is digitally signed and is read-only until its signatures are explicitly removed');
    }
    const replacement = derived || replaying ? undefined : replaceableInteraction(command);
    const before = replacement?.before ?? snapshot();
    const approval = command.validationApproval;
    if (replaying && approval?.command === validationFingerprint(command)) {
      command = { ...command,validationApproval:{...approval,generation:validationGeneration} };
    }
    const historyBefore = derived ? [...history] : undefined;
    // Undo restores workbook content, while identities already exposed by the session stay reserved.
    const ceiling = Math.max(issuedSheetIdCeiling, savedSheetIdCeiling);
    const baseAst = reserveXlsxWorkbookSheetIds(before.ast, ceiling);
    const objectIdentities = xlsxObjectIdentityAllocation(savedObjectSeed);
    const { working, result: change } = applyXlsxTransaction({
      ...before, ast: baseAst,
    }, command, { filePath, options, validationGeneration, calculateFeed, allocateObjectIdentity: objectIdentities.allocate });
    if (!change.changed) {
      if (replacement) {
        restore(before);
        validationGeneration += 1;
        cursor -= 1;
        history = history.slice(0,cursor);
        return Object.freeze({ changed:true, changedParts:replacement.result.changedParts,
          revision:cursor,replacedLast:true,removedLast:true });
      }
      return Object.freeze({ changed: false, changedParts: Object.freeze([]), revision: cursor,
        ...(derived ? { rollback: () => undefined } : {}) });
    }
    documentAst = working.ast;
    issuedSheetIdCeiling = Math.max(ceiling, xlsxWorkbookSheetIdCeiling(documentAst));
    validationGeneration += 1;
    sourceEntries = working.sourceEntries;
    recentCell = working.recentCell;
    const result = baseAst === before.ast ? change : Object.freeze({
      ...change,
      changedParts: Object.freeze([...new Set([...change.changedParts, baseAst.source.workbookPart])].sort()),
    });
    if (!derived) {
      let stored = command;
      if (replacement) {
        stored = {...command,xlsxInteraction:{id:command.xlsxInteraction.id}};
        if (approval) stored.validationApproval = {...approval,command:validationFingerprint(stored)};
        history[cursor - 1] = Object.freeze({ before,after:snapshot(),command:stored,result });
      } else {
        if (cleanCursor > cursor) cleanCursor = -1;
        history = history.slice(0, cursor);
        history.push(Object.freeze({ before, after: snapshot(), command, result }));
        cursor += 1;
      }
      // Persist the inputs needed to reproduce identities without replaying abandoned edits.
      const objectSeed = objectIdentities.usedSeed();
      const replayCommand = baseAst !== before.ast || objectSeed
        ? { kind: replayWithIdentities, command:stored, ceiling, ...(objectSeed ? { objectSeed } : {}) } : replacement ? stored : undefined;
      return Object.freeze({ ...result, revision: cursor,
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
    ast: () => documentAst,
    apply: (command) => mutate(command),
    replay(command) {
      if (command.kind !== replayWithIdentities) return mutate(command,{replaying:true});
      if (!Number.isInteger(command.ceiling) || command.ceiling < 0 || command.ceiling > maximumXlsxSheetId
          || typeof command.command?.kind !== 'string'
          || command.objectSeed !== undefined && !validXlsxObjectSeed(command.objectSeed)) {
        throw new Error('XLSX identity history is invalid');
      }
      return mutate(command.command, { savedSheetIdCeiling: command.ceiling, savedObjectSeed: command.objectSeed,replaying:true });
    },
    applyDerived: (command) => mutate(command, { derived: true }),
    undo() {
      if (cursor === 0) return false;
      restore(history[cursor - 1].before);
      cursor -= 1;
      validationGeneration += 1;
      return true;
    },
    redo() {
      if (cursor >= history.length) return false;
      restore(history[cursor].after);
      cursor += 1;
      validationGeneration += 1;
      return true;
    },
    serialize() {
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
      return projectXlsxWorkbookAst(liveWorkbook(), filePath, previewOptions.resourceUrlBuilder);
    },
    readWorkbookPage(request) {
      return readXlsxWorkbookAstPage(liveWorkbook(), request);
    },
    readWorkbookView(request) {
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
      if (request.view === 'shareRange') return readXlsxRangeSharing(documentAst,request,createXlsxDocumentSession);
      if (request.view === 'surveyIntake') return readXlsxSurveyIntake(materializedEntries(),documentAst,request);
      if (request.view === 'xmlMap') return readXlsxXmlMap(materializedEntries(),documentAst,request);
      if (request.view === 'foreign-clipboard') return { content: readForeignClipboardSource(documentAst,request) };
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
        const issues = preview.length ? applyXlsxTransaction(base,{kind:'document.batch',commands:preview},{
          filePath,options,validationGeneration,calculateFeed,collectValidation:true,allocateObjectIdentity:xlsxObjectIdentityAllocation().allocate,
        }).validationIssues : [];
        return { issues, approval: { generation: validationGeneration, command: validationFingerprint(command) } };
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
    readPart(partPath) {
      const normalized = normalizePartPath(partPath);
      if (!normalized) throw new Error(`Invalid OOXML part path: ${partPath}`);
      const bytes = materializedEntries().get(normalized);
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
