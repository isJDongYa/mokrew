// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/session.mjs
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { nextDocumentGuid } from '@mokrew/document/opc/opc/documentIdentifier';
import { readOoxmlArchive, writeOoxmlArchive } from '@mokrew/document/opc/opc/package';
import { discoverOoxmlDigitalSignatureParts, ooxmlContentTypeForPart, parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { removeOoxmlDigitalSignatures } from '@mokrew/document/opc/ooxml/digitalSignatures';
import { decryptOfficeOpenXmlPackage, encryptOfficeOpenXmlPackage } from '@mokrew/document/opc/ooxml/encryption';
import { normalizePartPath } from '@mokrew/document/opc/projection/pathUtils';
import {
  applyXlsxWorkbookAstCommand,
  parseXlsxWorkbookAst,
} from './ast/workbookAst.js';
import { applyXlsxMaterializedGridEdit, materializeXlsxWorkbookAst } from './ast/workbookMaterializer.js';
import { setXlsxMetadataIndexBaseHint } from './spreadsheet/metadata.js';
import { projectXlsxWorkbookAst, readXlsxWorkbookAstPage } from './ast/workbookProjection.js';
import { readWorkbookView } from './ast/workbenchProjection.js';
import { readXlsxRangeSharing } from './ast/shareRange.js';
import { readXlsxSurveyIntake } from './ast/surveyIntake.js';
import { readXlsxXmlMap } from './spreadsheet/xmlMappedFields.js';
import { editLinkedQueryRange, editLinkedWorkbook } from './spreadsheet/linkedWorkbookEditor.js';
import { retainXlsxFilterVisibility } from './ast/worksheetFilters.js';
import { applyXlsxWhatIf } from './ast/whatIfAnalysis.js';
import { editXlsxFormulaGroup } from './spreadsheet/formulaGroupEditor.js';
import { applyXlsxCommand } from './spreadsheet/commandProtocol.js';
import { appendXlsxCompoundRevision } from './spreadsheet/compoundRevision.js';
import { exportXlsxWorksheetCopy } from './spreadsheet/worksheetTransfer.js';
import { readForeignClipboardSource, planForeignClipboardPaste } from './ast/foreignClipboard.js';
import { applyXlsxRangeStyleEdit } from './spreadsheet/styleEditor.js';
import { applyXlsxThemeColors } from './spreadsheet/theme.js';
import { applyXlsxWorksheetPrintSettingsEdit } from './spreadsheet/worksheetPrint.js';
import { applyXlsxDefinedNameEdit } from './spreadsheet/definedNameEditor.js';
import { invalidateXlsxCalculationChain } from './spreadsheet/calculationChain.js';
import { convertXlsxConformance } from './spreadsheet/conformanceEditor.js';
import { resolveXlsxWorkbookPart } from './spreadsheet/package.js';
import { validateXlsxPackageForSave } from './spreadsheet/validation.js';
import { auditXlsxWorkbook } from './spreadsheet/workbookAudit.js';
import { recalculateXlsxAst } from './ast/calculation.js';
import { readXlsxRtdFeed, xlsxRtdReferences } from './spreadsheet/realTimeFeed.js';
import { applyXlsxStructuredTableCommand } from './spreadsheet/structuredTableCommands.js';
import { prepareXlsxSpillCommand } from './spreadsheet/dynamicSpillCommands.js';
import { readXlsxDataTool } from './ast/dataToolsView.js';
import { readXlsxRecordForm } from './ast/recordForm.js';
import { readXlsxAnalysisTool } from './ast/analysisTools.js';
import { readXlsxPivotTool } from './ast/pivotTool.js';
import { planXlsxPivotRevision, readXlsxPivotRevision } from './ast/pivotRevision.js';
import { applyXlsxPivotRevisionParts } from './spreadsheet/pivotDefinitionEditor.js';
import { applyXlsxPivotSlicerFilter,insertXlsxPivotSlicer,readXlsxPivotSlicerOptions } from './spreadsheet/pivotSlicerEditor.js';
import { applyXlsxPivotTimeline } from './spreadsheet/pivotTimelineEditor.js';
import { retainWorkbookCompatibilityLexicals } from './spreadsheet/compatibilitySource.js';
import { assertWorkbookProtection, nativeProtectionEdits } from './spreadsheet/protection.js';
import { workbookCompatibilityInspection } from './spreadsheet/compatibilityInspection.js';
import { workbookPackageInspection } from './spreadsheet/packageInspection.js';
import { documentFormat } from '@mokrew/contracts/file-format';
import { extname } from 'node:path';
import { createCipheriv, createDecipheriv, createHash, createHmac, randomBytes, timingSafeEqual } from 'node:crypto';
import { readXlsxValidationOptions } from './ast/validationView.js';
import { formatXlsxCellReference, parseXlsxCellReference } from './spreadsheet/cellReference.js';
import { sheetRange } from '@mokrew/document/sheet-layout';
import { readOfficeFileAttachment } from '@mokrew/document/opc/ooxml/embeddedFile';

const officeCryptography = { createCipheriv, createDecipheriv, createHash, createHmac, timingSafeEqual };
const officeEntropy = { bytes: randomBytes };

export function createXlsxDocumentSession(filePath, input, options = {}) {
  if (documentFormat(filePath) !== 'xlsx') throw new Error('XLSX document session requires a SpreadsheetML package extension');
  const originalBytes = Buffer.from(input);
  const physicalEntries = [];
  const originalEntries = readOoxmlArchive(originalBytes, {}, entry => physicalEntries.push(entry));
  const packageInspection = workbookPackageInspection(physicalEntries);
  const compatibilityInspection = workbookCompatibilityInspection();
  const preserveCompatibility = retainWorkbookCompatibilityLexicals(originalEntries);
  let packageSnapshot;
  let sourceEntries = originalEntries;
  resolveXlsxWorkbookPart(sourceEntries);
  let documentAst = parseXlsxWorkbookAst(sourceEntries, filePath, options);
  const originalAst = documentAst;
  let history = [];
  let cursor = 0;
  let cleanCursor = 0;
  let validationGeneration = 0;
  let legacyFallbackCount = 0;
  let digitalSignatureParts = discoverOoxmlDigitalSignatureParts(sourceEntries);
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
  const snapshot = () => Object.freeze({ ast: documentAst, sourceEntries, legacyFallbackCount, recentCell });
  const materializedEntries = () => preserveCompatibility(materializeXlsxWorkbookAst(documentAst, sourceEntries, options));
  const restore = (value) => {
    documentAst = value.ast;
    sourceEntries = value.sourceEntries;
    legacyFallbackCount = value.legacyFallbackCount;
    recentCell = value.recentCell;
    digitalSignatureParts = discoverOoxmlDigitalSignatureParts(materializedEntries());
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
    legacyFallbackCount,
  });
  const serializePackage = () => {
    if (documentAst === originalAst && sourceEntries === originalEntries) return originalBytes;
    const entries = materializedEntries();
    validateXlsxPackageForSave(entries);
    return writeOoxmlArchive(entries);
  };
  const visibleFormulaCell = (ast, command) => {
    const location = command.formulaViewport;
    if (typeof location?.reference !== 'string' || !ast.worksheets.has(location.sheetId)) return undefined;
    const reference = parseXlsxCellReference(location.reference);
    return { sheetId: location.sheetId, reference: formatXlsxCellReference(reference) };
  };
  const applyOne = (working, input, validationAccepted = false) => {
    assertWorkbookProtection(working.ast, working.sourceEntries, input);
    const { command, mutation } = prepareXlsxSpillCommand(working.ast, input);
    if (command.kind === 'workbook.captureRtd') {
      const reader = readXlsxRtdFeed(command.payload);
      const result = calculateFeed(working.ast, reader);
      return { ...working, ast: result.ast, result };
    }
    if (command.kind === 'workbook.recalculate' || command.kind === 'sheet.recalculate') {
      const sheetId = command.kind === 'sheet.recalculate' ? command.sheetId : undefined;
      if (command.kind === 'sheet.recalculate' && !working.ast.worksheets.has(sheetId)) throw new Error('找不到工作表');
      const result = recalculateXlsxAst(working.ast, { sheetId, recentCell: working.recentCell,
        visibleCell: visibleFormulaCell(working.ast, command) }, options);
      return { ...working, ast: result.ast, result };
    }
    if (command.kind === 'document.removeDigitalSignatures') {
      const entries = materializeXlsxWorkbookAst(working.ast, working.sourceEntries, options);
      const before = cloneEntries(entries);
      removeOoxmlDigitalSignatures(entries);
      const changedParts = changedArchiveParts(before, entries);
      return {
        ast: parseXlsxWorkbookAst(entries, filePath, options),
        sourceEntries: entries,
        fallbackCount: working.fallbackCount,
        result: legacyChangeResult(command, changedParts),
      };
    }
    const native = applyXlsxWorkbookAstCommand(working.ast, command, { ...options, validationAccepted });
    if (native) {
      if (!native.changed && native.validateMaterialization) {
        return { ...working, result: Object.freeze({ ...native, changedParts: Object.freeze([]) }) };
      }
      const edits = native.ast.gridEdits.slice(working.ast.gridEdits.length);
      const plannedEdits = native.changed && edits.length && edits.every(edit => edit.metadataPlan);
      const before = materializeXlsxWorkbookAst(working.ast, working.sourceEntries, options, plannedEdits);
      const fit = command.kind === 'sheet.autoFitColumns' || command.kind === 'sheet.autoFitRows';
      const materialize = fit || native.validateMaterialization;
      const validationEntries = materialize ? materializeXlsxWorkbookAst(native.ast, working.sourceEntries, options) : cloneEntries(before);
      if (plannedEdits && !materialize) {
        setXlsxMetadataIndexBaseHint(validationEntries, working.ast.metadataCatalog.indexBase);
        for (const edit of edits) applyXlsxMaterializedGridEdit(validationEntries, edit, options);
      } else if (!materialize && (!working.ast.metadataCatalog || native.changed)) applyXlsxCommand(validationEntries, command, options);
      return {
        ast: native.ast,
        sourceEntries: working.sourceEntries,
        fallbackCount: working.fallbackCount,
        result: Object.freeze({ ...native, changedParts: Object.freeze(changedArchiveParts(before, validationEntries)) }),
      };
    }
    const sourceEdit = mutation ? {
      nodeId: `xlsx:cell:${command.sheetId}:${command.cell}`, property: 'spillFormula',
      apply: entries => applyXlsxCommand(entries, command),
    } : xlsxSourceEdit(command, options.formulaEnvironment?.documentPath ?? filePath, working.ast, options.formulaEnvironment);
    if (sourceEdit) {
      const entries = materializeXlsxWorkbookAst(working.ast, working.sourceEntries, options);
      const before = cloneEntries(entries);
      sourceEdit.apply(entries);
      let changedParts = Object.freeze(changedArchiveParts(before, entries));
      let ast = changedParts.length ? retainXlsxFilterVisibility(working.ast,parseXlsxWorkbookAst(entries,filePath,options)) : working.ast;
      if (changedParts.length && ['sheet.insertCells','sheet.deleteCells'].includes(command.kind) && ast.workbook.calculation?.mode !== 'manual') {
        const calculated = recalculateXlsxAst(ast,{automatic:true},options);
        ast = calculated.ast;
        changedParts = Object.freeze([...new Set([...changedParts,...calculated.changedParts])].sort());
      }
      const { nodeId, property } = sourceEdit;
      const result = Object.freeze({
        changed: changedParts.length > 0,
        changedParts,
        changedNodeIds: Object.freeze(changedParts.length ? [nodeId] : []),
        structuralChanges: Object.freeze(changedParts.length ? [Object.freeze({ kind: 'property', nodeId, property })] : []),
        inverse: Object.freeze({ kind: 'xlsx.internal.restore', commandKind: command.kind }),
      });
      return !result.changed ? { ...working, result } : {
        ast,
        sourceEntries: entries,
        fallbackCount: working.fallbackCount,
        result,
      };
    }
    const entries = materializeXlsxWorkbookAst(working.ast, working.sourceEntries, options);
    const before = cloneEntries(entries);
    if (command.kind === 'document.setConformance') convertXlsxConformance(entries, command.conformance);
    else applyXlsxCommand(entries, command, options);
    const changedParts = changedArchiveParts(before, entries);
    return {
      ast: changedParts.length > 0 ? retainXlsxFilterVisibility(working.ast, parseXlsxWorkbookAst(entries, filePath, options)) : working.ast,
      sourceEntries: changedParts.length > 0 ? entries : working.sourceEntries,
      fallbackCount: changedParts.length > 0 ? working.fallbackCount + 1 : working.fallbackCount,
      result: legacyChangeResult(command, changedParts),
    };
  };
  const execute = (command) => {
    const commands = command.kind === 'document.batch' ? validateDocumentBatch(command) : [command];
    const approval = command.validationApproval;
    if (approval !== undefined && (!approval || approval.generation !== validationGeneration
        || approval.command !== validationFingerprint(command))) {
      throw new Error('The spreadsheet changed before the data validation warning was accepted');
    }
    let working = { ast: documentAst, sourceEntries, fallbackCount: legacyFallbackCount, recentCell };
    const results = [];
    const references = [];
    let recalculateWorkbook = false;
    const retiredDefinedNames = new Set();
    for (const nested of commands) {
      working = { ...applyOne(working, nested, approval !== undefined), recentCell: working.recentCell };
      results.push(working.result);
      if ((nested.kind === 'sheet.moveRange' || nested.kind === 'sheet.copyRange') && working.result.changed) {
        recalculateWorkbook = true;
        working.recentCell = [nested.destinationSheetId, nested.destinationCell];
      }
      if (working.result.changed && nested.kind==='workbook.setCalculation'
          && ['iterate','iterationCount','iterationDelta'].some(field=>nested[field]!==undefined)) recalculateWorkbook=true;
      if (working.result.changed && ['sheet.setFormControlLink','sheet.setFormCheckboxState'].includes(nested.kind)) {
        const drawings = working.ast.preview.workbook.sheets.find(sheet => sheet.id === nested.sheetId)?.drawings;
        const control = drawings?.find(item => item.control?.id === String(nested.controlId))?.control;
        const area = control?.linkedCell && sheetRange(control.linkedCell);
        if (area) {
          const target = area.sheet === undefined ? nested.sheetId
            : working.ast.workbook.sheets.find(sheet => sheet.name.toLowerCase() === area.sheet.toLowerCase())?.id;
          if (target) {
            working.recentCell = [target,formatXlsxCellReference(area.start)];
            references.push(working.recentCell);
          }
        }
      }
      if (working.result.changed && ['workbook.moveDefinedNameScope','workbook.deleteDefinedName'].includes(nested.kind))
        retiredDefinedNames.add(nested.name.toLocaleLowerCase('und'));
      if (working.result.changed && ['sheet.manageStructuredTable','sheet.sortRange','sheet.applyWhatIfScenario','sheet.applyGoalSeek','sheet.editFormulaGroup','workbook.upsertDefinedName',
        'workbook.moveDefinedNameScope','workbook.deleteDefinedName'].includes(nested.kind)
        && !String(nested.name ?? '').toLowerCase().startsWith('_xlnm.')) recalculateWorkbook = true;
      if (working.result.changed && ['workbook.deleteSheet', 'sheet.insertRows', 'sheet.deleteRows',
        'sheet.insertColumns', 'sheet.deleteColumns', 'sheet.setOutline'].includes(nested.kind)) {
        recalculateWorkbook = true;
      }
      if (working.result.changed && (nested.kind === 'sheet.moveCell' || nested.kind === 'sheet.copyCell'
          && ['all','formulas','values'].includes(nested.paste))) {
        working.recentCell = [nested.destinationSheetId,nested.destinationCell];
        references.push(working.recentCell);
        if (nested.kind === 'sheet.moveCell') references.push([nested.sourceSheetId,nested.sourceCell]);
      }
      if (['sheet.setCell', 'sheet.setRange', 'sheet.setTypedCell', 'sheet.autoSumSelection', 'sheet.mergeCells', 'sheet.unmergeCells', 'sheet.textToColumns', 'sheet.removeDuplicates', 'sheet.appendRecord', 'sheet.categorizedSubtotal', 'sheet.consolidateRanges', 'sheet.createPivotTable'].includes(nested.kind)) {
        for (const nodeId of working.result.changedNodeIds ?? []) {
          const split = nodeId.lastIndexOf(':');
          if (nodeId.startsWith('xlsx:cell:')) {
            working.recentCell = [nodeId.slice('xlsx:cell:'.length, split), nodeId.slice(split + 1)];
            references.push(working.recentCell);
          }
        }
      }
    }
    const directNodes=command.revisionIdentity ? results.flatMap(result=>result.changedNodeIds ?? []) : [];
    if ((recalculateWorkbook || references.length) && working.ast.workbook.calculation?.mode !== 'manual') {
      const result = recalculateXlsxAst(working.ast, { ...(recalculateWorkbook ? {} : { references }),
        recentCell: working.recentCell, visibleCell: visibleFormulaCell(working.ast, command),
        ...(retiredDefinedNames.size ? { retiredDefinedNames } : {}) }, options);
      working = { ...working, ast: result.ast };
      results.push(result);
    }
    let result=mergeChangeResults(command,results);
    if (command.kind==='document.batch' && command.revisionIdentity && result.changed
      && documentAst.workbook.revisionHistory?.headers?.trackRevisions) {
      const entries=materializeXlsxWorkbookAst(working.ast,working.sourceEntries,options);
      const parts=appendXlsxCompoundRevision(entries,documentAst,working.ast,directNodes,command.revisionIdentity);
      if (parts.length) {
        working={...working,sourceEntries:entries,ast:retainXlsxFilterVisibility(working.ast,parseXlsxWorkbookAst(entries,filePath,options))};
        result=Object.freeze({...result,changedParts:Object.freeze([...new Set([...result.changedParts,...parts])].sort())});
      }
    }
    return { working,result };
  };
  const mutate = (command, { derived = false } = {}) => {
    if (command.kind !== 'document.removeDigitalSignatures' && digitalSignatureParts.length > 0) {
      throw new Error('This OOXML package is digitally signed and is read-only until its signatures are explicitly removed');
    }
    const before = snapshot();
    const historyBefore = derived ? [...history] : undefined;
    const { working, result } = execute(command);
    if (!result.changed) {
      return Object.freeze({ changed: false, changedParts: Object.freeze([]), revision: cursor,
        ...(derived ? { rollback: () => undefined } : {}) });
    }
    documentAst = working.ast;
    validationGeneration += 1;
    sourceEntries = working.sourceEntries;
    legacyFallbackCount = working.fallbackCount;
    recentCell = working.recentCell;
    digitalSignatureParts = discoverOoxmlDigitalSignatureParts(materializedEntries());
    if (!derived) {
      history = history.slice(0, cursor);
      history.push(Object.freeze({ before, after: snapshot(), command, result }));
      cursor += 1;
      return Object.freeze({ ...result, revision: cursor });
    }
    if (history[cursor - 1]) history[cursor - 1] = Object.freeze({ ...history[cursor - 1], after: snapshot() });
    if (history[cursor]) history[cursor] = Object.freeze({ ...history[cursor], before: snapshot() });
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
      cleanCursor = cursor;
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
      cleanCursor = cursor;
      encryptedSource = true;
      return output;
    },
    saveAs(targetPath) {
      if (extname(filePath).toLowerCase() !== extname(targetPath).toLowerCase()) throw new Error(`Cannot save XLSX session as ${targetPath}`);
      return session.save();
    },
    acceptSaved: () => { cleanCursor = cursor; },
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
      if (request.view === 'foreign-paste') return planForeignClipboardPaste(documentAst.workbook.properties.dateSystem,request);
      if (['textToColumns', 'duplicateRows', 'duplicateCells'].includes(request.view)) return readXlsxDataTool(documentAst, request);
      if (['categorizedSubtotal', 'consolidateRanges', 'cleanupPreview'].includes(request.view)) return readXlsxAnalysisTool(documentAst,request);
      if (request.view === 'pivotSource' || request.view === 'pivotPlan') return readXlsxPivotTool(documentAst,request);
      if (request.view === 'pivotRevision') return readXlsxPivotRevision(documentAst,request);
      if (request.view === 'pivotSlicerOptions') return readXlsxPivotSlicerOptions(documentAst,request);
      if (request.view === 'recordForm') return readXlsxRecordForm(documentAst,request);
      if (request.view === 'validationOptions') return readXlsxValidationOptions(documentAst, request, options);
      if (request.view === 'validateInput') {
        const command = request.command;
        const commands = command.kind === 'document.batch' ? validateDocumentBatch(command) : [command];
        let candidate = documentAst;
        const issues = [];
        for (const item of commands) {
          if (!['sheet.setCell', 'sheet.setRange', 'sheet.setTypedCell', 'sheet.appendRecord', 'sheet.categorizedSubtotal', 'sheet.consolidateRanges', 'sheet.createPivotTable'].includes(item.kind)) continue;
          const planned = applyXlsxWorkbookAstCommand(candidate, item, { ...options, collectValidation: true });
          if (!planned) continue;
          candidate = planned.ast;
          issues.push(...(planned.validationIssues ?? []));
        }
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
      digitalSignatureParts = Object.freeze([]);
    },
  };
  return Object.freeze(session);
}

const annotationEdits = new Map([
  ['sheet.setComment', 'note'], ['sheet.deleteComment', 'note'],
  ['sheet.addThreadedComment', 'thread'], ['sheet.deleteThreadedComment', 'thread'],
  ['sheet.setThreadedCommentDone', 'threadStatus'],
]);

function xlsxSourceEdit(command, filePath, workbook, formulaEnvironment) {
  if(command.kind==='sheet.filterPivotTimeline') return {nodeId:String(command.cachePart),property:'timelineSelection',
    apply:entries=>applyXlsxPivotTimeline(entries,workbook,command)};
  if(command.kind==='sheet.filterPivotSlicer') return {nodeId:String(command.cachePart),property:'slicerSelection',
    apply:entries=>applyXlsxPivotSlicerFilter(entries,workbook,command)};
  if(command.kind==='sheet.insertPivotSlicer') return {nodeId:String(command.pivotId),property:'slicer',
    apply:entries=>insertXlsxPivotSlicer(entries,workbook,command)};
  if (command.kind==='sheet.revisePivotFields'||command.kind==='sheet.refreshPivotCache') return {
    nodeId:String(command.pivotId),property:command.kind==='sheet.refreshPivotCache'?'pivotCache':'pivotFields',
    apply:entries=>applyXlsxPivotRevisionParts(entries,planXlsxPivotRevision(workbook,command)),
  };
  if (command.kind==='sheet.editFormulaGroup') return {
    nodeId:`xlsx:worksheet:${command.sheetId}:formula-group:${command.master}`,property:'groupedFormula',
    apply:entries=>editXlsxFormulaGroup(entries,workbook,command),
  };
  if (['sheet.saveWhatIfScenario','sheet.applyWhatIfScenario','sheet.createWhatIfTable','sheet.applyGoalSeek'].includes(command.kind)) return {
    nodeId: `xlsx:worksheet:${command.sheetId}:what-if`,property:'whatIf',
    apply: entries => applyXlsxWhatIf(entries,command,workbook,formulaEnvironment),
  };
  if (['workbook.replaceLinkedWorkbook', 'workbook.refreshLinkedWorkbook'].includes(command.kind)) return {
    nodeId: `xlsx:external-workbook:${command.part}`, property: 'externalWorkbook',
    apply: entries => editLinkedWorkbook(entries, workbook, command, filePath),
  };
  if (command.kind === 'sheet.setQueryTableRange') return {
    nodeId: `xlsx:worksheet:${command.sheetId}:query:${command.part}`, property: 'range',
    apply: entries => editLinkedQueryRange(entries, workbook, command),
  };
  if (command.kind === 'sheet.sortRange') return {
    nodeId: `xlsx:worksheet:${command.sheetId}:sort`,
    property: 'sortState',
    apply: entries => applyXlsxCommand(entries, command),
  };
  if (command.kind === 'sheet.manageStructuredTable') return {
    nodeId: `xlsx:worksheet:${command.sheetId}:table:${command.tableId ?? command.name}`,
    property: 'structuredTable',
    apply: entries => applyXlsxStructuredTableCommand(entries, command),
  };
  if (command.kind === 'sheet.moveRange' || command.kind === 'sheet.copyRange') return {
    nodeId: `xlsx:worksheet:${command.destinationSheetId}:${command.kind === 'sheet.moveRange' ? 'cut' : 'paste'}:${command.destinationCell}`,
    property: command.kind === 'sheet.moveRange' ? 'moveRange' : 'copyRange',
    apply: entries => applyXlsxCommand(entries, command),
  };
  if (['workbook.addSheet', 'workbook.copySheet', 'workbook.deleteSheet', 'sheet.setTabColor', 'sheet.setOutline'].includes(command.kind)) return {
    nodeId: command.sheetId ? `xlsx:worksheet:${command.sheetId}` : 'xlsx:workbook',
    property: command.kind.split('.')[1], apply: entries => applyXlsxCommand(entries, command),
  };
  if (command.kind === 'workbook.renameSheet') return {
    nodeId: `xlsx:worksheet:${command.sheetId}`, property: 'name',
    apply: entries => applyXlsxCommand(entries, command),
  };
  if (['workbook.importDelimitedSheet', 'workbook.importWorksheet', 'workbook.createChartDashboard'].includes(command.kind)) return {
    nodeId: 'xlsx:workbook:structure', property: 'worksheets',
    apply: entries => applyXlsxCommand(entries, command),
  };
  if (['sheet.insertRows', 'sheet.deleteRows', 'sheet.insertColumns', 'sheet.deleteColumns'].includes(command.kind)) return {
    nodeId: `xlsx:worksheet:${command.sheetId}:grid`, property: command.kind.endsWith('Rows') ? 'rows' : 'columns',
    apply: entries => applyXlsxCommand(entries, command),
  };
  if (command.kind === 'sheet.insertCells' || command.kind === 'sheet.deleteCells') return {
    nodeId: `xlsx:worksheet:${command.sheetId}:grid`, property: command.kind.split('.')[1],
    apply: entries => applyXlsxCommand(entries,command),
  };
  if (command.kind === 'sheet.setBackgroundImage') return {
    nodeId: `xlsx:worksheet:${command.sheetId}`, property: 'backgroundImage',
    apply: entries => applyXlsxCommand(entries,command),
  };
  if (annotationEdits.has(command.kind)) return {
    nodeId: `xlsx:worksheet:${command.sheetId}:review:${command.commentId ?? command.parentId ?? command.cell}`,
    property: annotationEdits.get(command.kind), apply: entries => applyXlsxCommand(entries, command),
  };
  if (nativeProtectionEdits.has(command.kind)) return {
    nodeId: command.kind === 'workbook.setSecurity' ? 'xlsx:workbook' : 'xlsx:worksheet:' + command.sheetId,
    property: command.kind === 'sheet.setProtectedRanges' ? 'protectedRanges' : 'protection',
    apply: entries => applyXlsxCommand(entries, command),
  };
  if (command.kind === 'sheet.setRangeStyle') return {
    nodeId: `xlsx:range-format:${command.sheetId}:${command.range}`,
    property: 'style', apply: entries => applyXlsxRangeStyleEdit(entries, command),
  };
  if (command.kind === 'workbook.setThemeColors') return {
    nodeId: 'xlsx:workbook:theme', property: 'themeColors', apply: entries => applyXlsxThemeColors(entries, command),
  };
  if (command.kind === 'sheet.setPrintSettings') return {
    nodeId: `xlsx:worksheet:${command.sheetId}:print`, property: 'printSettings',
    apply: entries => applyXlsxWorksheetPrintSettingsEdit(entries, command),
  };
  if (command.kind === 'sheet.insertCellImage') return {
    nodeId: `xlsx:cell:${command.sheetId}:${command.cell}`, property: 'cellImage',
    apply: entries => applyXlsxCommand(entries, command),
  };
  if (['sheet.setFormControlLink','sheet.setFormCheckboxState'].includes(command.kind)) return {
    nodeId: `xlsx:worksheet:${command.sheetId}:control:${command.controlId}`,
    property: command.kind === 'sheet.setFormControlLink' ? 'linkedCell' : 'checked', apply: entries => applyXlsxCommand(entries,command),
  };
  if (['sheet.setHyperlink','sheet.deleteHyperlink'].includes(command.kind)) return {
    nodeId: `xlsx:worksheet:${command.sheetId}:link:${command.range}`, property:'hyperlink', apply: entries=>applyXlsxCommand(entries,command),
  };
  if (['sheet.addImage','sheet.addShape','sheet.addTextBox','sheet.addWordArt','sheet.addFormCheckbox','sheet.addCamera','sheet.addFileAttachment'].includes(command.kind)) return {
    nodeId: `xlsx:worksheet:${command.sheetId}`, property: 'drawings',
    apply: entries => applyXlsxCommand(entries, command),
  };
  if (['sheet.setDrawingAnchor','sheet.replaceDrawingImage','sheet.setDrawingAlternativeText'].includes(command.kind)) return {
    nodeId: `xlsx:${command.drawingId}`, property: command.kind === 'sheet.setDrawingAnchor' ? 'anchor'
      : command.kind === 'sheet.replaceDrawingImage' ? 'media' : 'alternativeText',
    apply: entries => applyXlsxCommand(entries, command),
  };
  if (['sheet.insertSparkline','sheet.setSparklineGroup','sheet.deleteSparklineGroup','sheet.setSparklineType'].includes(command.kind)) return {
    nodeId: `xlsx:worksheet:${command.sheetId}${command.groupId ? ':' + command.groupId : ''}`,
    property: command.kind === 'sheet.setSparklineType' ? 'sparklineType' : 'sparklines',
    apply: entries => applyXlsxCommand(entries,command),
  };
  if (command.kind === 'sheet.refreshChartCaches') return {
    nodeId: `xlsx:${command.drawingId}`, property: 'chartCaches', apply: entries => applyXlsxCommand(entries,command),
  };
  if (command.kind === 'sheet.refreshWorksheetCharts') return {
    nodeId: `xlsx:worksheet:${command.sheetId}`, property: 'chartCaches', apply: entries => applyXlsxCommand(entries, command),
  };
  if (['sheet.addChart', 'sheet.moveChartToSheet', 'sheet.createPivotChart', 'sheet.updateChartSeries', 'sheet.setChartType', 'sheet.setChartCategoryAxis',
    'sheet.setChartTrendline', 'sheet.setChartSecondaryAxis', 'sheet.setChartAxisScale', 'sheet.setChartLegend',
    'sheet.setChartDataLabels', 'sheet.setChartErrorBars'].includes(command.kind)) return {
    nodeId: command.drawingId ? `xlsx:${command.drawingId}` : `xlsx:worksheet:${command.sheetId}`,
    property: command.kind.startsWith('sheet.setChart') ? command.kind.slice('sheet.setChart'.length, 'sheet.setChart'.length + 1).toLowerCase()
      + command.kind.slice('sheet.setChart'.length + 1) : command.drawingId ? 'series' : 'drawings',
    apply: entries => applyXlsxCommand(entries, command, { workbookName: String(filePath).split(/[\\/]/u).at(-1) }),
  };
  if (command.scopeSheetId && /^_xlnm\.(?:Print_Area|Print_Titles)$/u.test(command.name ?? '')
      && ['workbook.upsertDefinedName', 'workbook.deleteDefinedName'].includes(command.kind)) {
    const kind = command.kind === 'workbook.deleteDefinedName' ? 'deleteDefinedName' : 'upsertDefinedName';
    return {
      nodeId: `xlsx:worksheet:${command.scopeSheetId}:print:${command.name}`, property: 'definedName',
      apply: entries => applyXlsxDefinedNameEdit(entries, { ...command, kind }),
    };
  }
  if (['workbook.upsertDefinedName','workbook.moveDefinedNameScope','workbook.deleteDefinedName'].includes(command.kind)) {
    return {
      nodeId: `xlsx:defined-name:${command.scopeSheetId ?? 'workbook'}:${command.name}`,
      property: 'definedName',
      apply: entries => {
        if (command.kind !== 'workbook.moveDefinedNameScope') return applyXlsxCommand(entries,command);
        const parts = applyXlsxDefinedNameEdit(entries,{ ...command,kind:'moveDefinedNameScope' });
        if (parts.length) invalidateXlsxCalculationChain(entries);
      },
    };
  }
}

function validationFingerprint({ validationApproval, ...command }) {
  return JSON.stringify(command);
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

function validateDocumentBatch(command) {
  if (!Array.isArray(command.commands)) throw new TypeError('Document batch commands must be an array');
  if (command.commands.length === 0) throw new RangeError('Document batch commands must not be empty');
  if (command.commands.length > 1_000) throw new RangeError('Document batch cannot contain more than 1,000 commands');
  for (const [index, nested] of command.commands.entries()) {
    if (!nested || typeof nested !== 'object' || Array.isArray(nested) || typeof nested.kind !== 'string') {
      throw new TypeError(`Document batch command ${index} must be an edit command object`);
    }
    if (nested.kind === 'document.batch') throw new TypeError('Nested document batches are not supported');
    if (nested.kind === 'document.removeDigitalSignatures') throw new TypeError('Digital signature removal must be an explicit standalone command');
  }
  return command.commands;
}

function legacyChangeResult(command, changedParts) {
  return Object.freeze({
    changed: changedParts.length > 0,
    changedParts: Object.freeze(changedParts),
    changedNodeIds: Object.freeze([]),
    structuralChanges: Object.freeze([]),
    inverse: Object.freeze({ kind: 'xlsx.internal.restore', commandKind: command.kind }),
  });
}

function mergeChangeResults(command, results) {
  const changed = results.filter((result) => result.changed);
  if (changed.length === 0) return Object.freeze({ changed: false, changedParts: Object.freeze([]) });
  const unique = (values) => Object.freeze([...new Set(values)]);
  return Object.freeze({
    changed: true,
    changedParts: unique(changed.flatMap(({ changedParts = [] }) => changedParts)),
    changedNodeIds: unique(changed.flatMap(({ changedNodeIds = [] }) => changedNodeIds)),
    structuralChanges: Object.freeze(changed.flatMap(({ structuralChanges = [] }) => structuralChanges)),
    inverse: command.kind === 'document.batch'
      ? Object.freeze({ kind: 'document.batch', commands: Object.freeze(changed.map(({ inverse }) => inverse).reverse()) })
      : changed[0].inverse,
  });
}

function changedArchiveParts(before, after) {
  return [...new Set([...before.keys(), ...after.keys()])].filter((entryPath) => {
    const left = before.get(entryPath);
    const right = after.get(entryPath);
    return !left || !right || !Buffer.from(left).equals(Buffer.from(right));
  }).sort();
}

function cloneEntries(entries) {
  return new Map([...entries].map(([partPath, bytes]) => [partPath, Buffer.from(bytes)]));
}
