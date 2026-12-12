// @ts-nocheck
import { removeOoxmlDigitalSignatures } from '@mokrew/document/opc/ooxml/digitalSignatures';
import { sheetRange } from '@mokrew/document/sheet-layout';
import { recalculateXlsxAst } from '../ast/calculation.js';
import { mergedRangeCoveringCell } from '../ast/mergedRanges.js';
import { inspectXlsxDataValidationInputs, xlsxTransferValidationTargets } from '../ast/validationView.js';
import { retainXlsxFilterVisibility } from '../ast/worksheetFilters.js';
import { xlsxArchiveView } from '../opc/archiveView.js';
import { compareXlsxPartStates, diffXlsxPartState, snapshotXlsxAuthoredParts, snapshotXlsxPartState, xlsxPartDrafts } from '../opc/partTrees.js';
import { applyXlsxMaterializedGridEdit, writeXlsxWorkbookChanges } from '../opc/workbookPartEdits.js';
import { parseXlsxWorkbookAst } from '../parser/workbook.js';
import { formatXlsxCellReference, parseXlsxCellReference } from '../spreadsheet/cellReference.js';
import { applyXlsxCommand } from '../spreadsheet/commandProtocol.js';
import { appendXlsxCompoundRevision } from '../spreadsheet/compoundRevision.js';
import { prepareXlsxSpillCommand } from '../spreadsheet/dynamicSpillCommands.js';
import { assertXlsxArrayWriteRange } from '../spreadsheet/formulaGroupEditor.js';
import { setXlsxMetadataIndexBaseHint } from '../spreadsheet/metadata.js';
import { assertWorkbookProtection } from '../spreadsheet/protection.js';
import { readXlsxRtdFeed } from '../spreadsheet/realTimeFeed.js';
import { editXlsxSourceParts } from './sourceTransaction.js';
import { xlsxSourceEdit } from './sourceCommands.js';
import { applyXlsxWorkbookAstCommand } from './workbook.js';

function stageWorkbookParts(ast, resources, options, keepMetadataIndexBase = false) {
  return editXlsxSourceParts(ast.source.xmlParts, resources,
    entries => writeXlsxWorkbookChanges(entries, ast, options, keepMetadataIndexBase));
}

function stageSourceEdit(working, filePath, options, apply, allocateObjectIdentity) {
  let changedParts;
  const draft = editXlsxSourceParts(working.ast.source.xmlParts, working.sourceEntries, entries => {
    writeXlsxWorkbookChanges(entries, working.ast, options);
    const previous = snapshotXlsxPartState(entries);
    apply(entries);
    changedParts = diffXlsxPartState(previous, entries);
  }, allocateObjectIdentity);
  if (!changedParts.length) return { ...working, changedParts };
  const ast = retainXlsxFilterVisibility(working.ast, parseXlsxWorkbookAst(draft.entries, filePath, options, draft.xmlParts));
  return { ...working, ast, sourceEntries: draft.entries, changedParts };
}
function visibleFormulaCell(ast, command) {
  const location = command.formulaViewport;
  if (typeof location?.reference !== 'string' || !ast.worksheets.has(location.sheetId)) return undefined;
  const reference = parseXlsxCellReference(location.reference);
  return { sheetId: location.sheetId, reference: formatXlsxCellReference(reference) };
}

function updateCalculationCompletion(ast, calculationCompleted) {
  const change = applyXlsxWorkbookAstCommand(ast, { kind:'workbook.setCalculation', calculationCompleted });
  return { ...change, changedParts: change.changed ? [ast.source.workbookPart] : [] };
}

function applyOne(working, input, { filePath, options, calculateFeed, allocateObjectIdentity }) {
  assertWorkbookProtection(working.ast, xlsxArchiveView(working.sourceEntries, working.ast.source.xmlParts), input);
  assertXlsxArrayWriteRange(working.ast,input);
  if (input.kind === 'sheet.moveCell' || input.kind === 'sheet.copyCell' && !['formats','validation'].includes(input.paste)) {
    const sheet = working.ast.worksheets.get(input.destinationSheetId);
    const {row,column} = parseXlsxCellReference(input.destinationCell);
    const merge = sheet && mergedRangeCoveringCell(sheet,row,column);
    if (merge && merge.topLeftCell !== input.destinationCell) {
      throw new Error(`目标 ${input.destinationCell} 属于合并区域 ${merge.reference}。请选择左上格或完整合并区域。`);
    }
  }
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
    if (!sheetId && working.ast.workbook.calculation?.mode === 'manual' && result.calculationFinished) {
      const completion = updateCalculationCompletion(result.ast,true);
      return { ...working, ast:completion.ast, result:{ ...mergeChangeResults(command,[result,completion]),calculationFinished:true } };
    }
    return { ...working, ast: result.ast, result };
  }
  const native = applyXlsxWorkbookAstCommand(working.ast, command, { ...options, allocateObjectIdentity });
  if (native) {
    if (!native.changed && native.validateMaterialization) {
      return { ...working, result: Object.freeze({ ...native, changedParts: Object.freeze([]) }) };
    }
    const edits = native.ast.gridEdits.slice(working.ast.gridEdits.length);
    const plannedEdits = native.changed && edits.length && edits.every(edit => edit.metadataPlan);
    const before = stageWorkbookParts(working.ast, working.sourceEntries, options, plannedEdits);
    const fit = command.kind === 'sheet.autoFitColumns' || command.kind === 'sheet.autoFitRows';
    const after = fit || native.validateMaterialization
      ? stageWorkbookParts(native.ast, working.sourceEntries, options)
      : editXlsxSourceParts(before.xmlParts, before.entries, entries => {
        if (plannedEdits) {
          setXlsxMetadataIndexBaseHint(entries, working.ast.metadataCatalog.indexBase);
          for (const edit of edits) applyXlsxMaterializedGridEdit(entries, edit, options);
        } else if (!working.ast.metadataCatalog || native.changed) {
          applyXlsxCommand(entries, command, options);
        }
      }, allocateObjectIdentity);
    const changedParts = compareXlsxPartStates(
      snapshotXlsxAuthoredParts(before.xmlParts, before.entries),
      snapshotXlsxAuthoredParts(after.xmlParts, after.entries),
    );
    return { ...working, ast: native.ast, result: Object.freeze({ ...native, changedParts }) };
  }
  const sourceEdit = command.kind === 'document.removeDigitalSignatures' ? {
    nodeId: 'xlsx:workbook:signatures', property: 'signatures',
    apply: entries => removeOoxmlDigitalSignatures(entries, undefined, xlsxPartDrafts(entries)),
  } : mutation ? {
    nodeId: `xlsx:cell:${command.sheetId}:${command.cell}`, property: 'spillFormula',
    apply: entries => applyXlsxCommand(entries, command, options),
  } : xlsxSourceEdit(command, options.formulaEnvironment?.documentPath ?? filePath, working.ast, options.formulaEnvironment, options);
  if (!sourceEdit) throw new Error('XLSX does not support edit command ' + command.kind);

  let { ast, sourceEntries, changedParts } = stageSourceEdit(working, filePath, options, sourceEdit.apply, allocateObjectIdentity);
  if (changedParts.length && ['sheet.insertCells', 'sheet.deleteCells'].includes(command.kind) && ast.workbook.calculation?.mode !== 'manual') {
    const calculated = recalculateXlsxAst(ast, { automatic: true }, options);
    ast = calculated.ast;
    changedParts = Object.freeze([...new Set([...changedParts, ...calculated.changedParts])].sort());
  }
  const { nodeId, property } = sourceEdit;
  const changed = changedParts.length > 0;
  const result = Object.freeze({
    changed, changedParts,
    ...(['sheet.setCell','sheet.setTypedCell'].includes(input.kind) && changed
      ? {validationTargets:[{sheet:input.sheetId ?? input.sheet,cell:input.cell}]} : {}),
    changedNodeIds: Object.freeze(changed ? [nodeId] : []),
    structuralChanges: Object.freeze(changed ? [Object.freeze({ kind: 'property', nodeId, property })] : []),
    inverse: Object.freeze({ kind: 'xlsx.internal.restore', commandKind: command.kind }),
  });
  return { ...working, ast, sourceEntries, result };
}

export function applyXlsxTransaction(initial, command, { filePath, options, validationGeneration, calculateFeed, allocateObjectIdentity, collectValidation }) {
  const commands = command.kind === 'document.batch' ? validateDocumentBatch(command) : [command];
  const approval = command.validationApproval;
  if (approval !== undefined && (!approval || approval.generation !== validationGeneration
      || approval.command !== validationFingerprint(command))) {
    throw new Error('The spreadsheet changed before the data validation warning was accepted');
  }
  let working = initial;
  const results = [];
  const references = [];
  const validationTargets = new Map();
  const addValidation = (item, initialRules = false) => {
    const model = working.ast.worksheets.get(item.sheet) ?? [...working.ast.worksheets.values()].find(sheet => sheet.name === item.sheet);
    if (!model) return;
    const key = model.id + '!' + item.cell;
    if (initialRules || !validationTargets.has(key)) validationTargets.set(key,{...item,sheet:model.id});
  };
  let recalculateWorkbook = false;
  let manualEdits = false;
  let resumedAutomatic = false;
  const retiredDefinedNames = new Set();
  for (const nested of commands) {
    const wasManual = working.ast.workbook.calculation?.mode === 'manual';
    const precedingReferences = references.length;
    let recalculateAll = false;
    working = applyOne(working, nested, { filePath, options, calculateFeed, allocateObjectIdentity });
    const { mode, calculationCompleted } = working.ast.workbook.calculation ?? {};
    results.push(working.result);
    if (working.result.changed) {
      for (const item of working.result.validationTargets ?? []) addValidation(item);
      for (const item of xlsxTransferValidationTargets(initial.ast,nested)) addValidation(item,true);
    }
    if ((nested.kind === 'sheet.moveRange' || nested.kind === 'sheet.copyRange') && working.result.changed) {
      recalculateAll = true;
      working.recentCell = [nested.destinationSheetId, nested.destinationCell];
    }
    if (working.result.changed && nested.kind==='workbook.setCalculation'
        && ['iterate','iterationCount','iterationDelta'].some(field=>nested[field]!==undefined)) recalculateAll=true;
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
    if (working.result.changed && ['sheet.manageStructuredTable','sheet.sortRange','sheet.setPivotGroupCollapsed','sheet.filterPivotField','sheet.applyWhatIfScenario','sheet.applyGoalSeek','sheet.editFormulaGroup','workbook.upsertDefinedName',
      'workbook.moveDefinedNameScope','workbook.deleteDefinedName'].includes(nested.kind)
      && !String(nested.name ?? '').toLowerCase().startsWith('_xlnm.')) recalculateAll = true;
    if (working.result.changed && (['sheet.setAutoFilterColumn','sheet.setAutoFilter','sheet.filterRange'].includes(nested.kind)
      || nested.kind==='sheet.setRowProperties' && 'hidden' in nested)) recalculateAll=true;
    if (working.result.changed && ['workbook.deleteSheet', 'sheet.insertRows', 'sheet.deleteRows',
      'sheet.insertColumns', 'sheet.deleteColumns', 'sheet.moveRows', 'sheet.moveColumns', 'sheet.setOutline'].includes(nested.kind)) {
      recalculateAll = true;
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
    if (mode === 'manual') {
      if (nested.kind === 'workbook.recalculate' && working.result.calculationFinished) manualEdits = false;
      else if (recalculateAll || references.length > precedingReferences
        || working.result.changed && ['sheet.insertCells','sheet.deleteCells'].includes(nested.kind)) manualEdits = true;
    } else if (wasManual && (manualEdits || calculationCompleted === false)) {
      recalculateAll = true;
      resumedAutomatic = mode === 'auto';
    }
    recalculateWorkbook ||= recalculateAll;
  }
  const validationIssues = inspectXlsxDataValidationInputs(working.ast,validationTargets.values(),options);
  if (collectValidation) return { validationIssues };
  const confirmation = validationIssues.find(issue => issue.severity === 'stop') ?? (approval ? undefined : validationIssues[0]);
  if (confirmation) {
    const defaults = { stop: 'XLSX data validation rejected the input', warning: 'XLSX data validation warning', information: 'XLSX data validation information' };
    throw new Error([confirmation.title || defaults[confirmation.severity], confirmation.message, confirmation.cell].filter(Boolean).join(' · '));
  }
  const directNodes=command.revisionIdentity ? results.flatMap(result=>result.changedNodeIds ?? []) : [];
  if (working.ast.workbook.calculation?.mode === 'manual') {
    if (manualEdits && working.ast.worksheets.values().some(sheet=>sheet.cells.some(cell=>cell.formula))) {
      const completion = updateCalculationCompletion(working.ast,false);
      working = { ...working, ast:completion.ast };
      results.push(completion);
    }
  } else if (recalculateWorkbook || references.length) {
    const result = recalculateXlsxAst(working.ast, { ...(recalculateWorkbook ? { automatic:true } : { references }),
      recentCell: working.recentCell, visibleCell: visibleFormulaCell(working.ast, command),
      ...(retiredDefinedNames.size ? { retiredDefinedNames } : {}) }, options);
    working = { ...working, ast: result.ast };
    results.push(result);
    if (resumedAutomatic && result.calculationFinished) {
      const completion = updateCalculationCompletion(working.ast,true);
      working = { ...working, ast:completion.ast };
      results.push(completion);
    }
  }
  let result=mergeChangeResults(command,results);
  if (command.kind==='document.batch' && command.revisionIdentity && result.changed
    && initial.ast.workbook.revisionHistory?.headers?.trackRevisions) {
    const { changedParts, ...next } = stageSourceEdit(working, filePath, options, entries =>
      appendXlsxCompoundRevision(entries, initial.ast, working.ast, directNodes, command.revisionIdentity));
    if (changedParts.length) {
      working = next;
      result = Object.freeze({ ...result, changedParts: Object.freeze([...new Set([...result.changedParts, ...changedParts])].sort()) });
    }
  }
  return { working,result };
}

export function validateDocumentBatch(command) {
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

export function validationFingerprint({ validationApproval, revisionIdentity, ...command }) {
  return JSON.stringify(command);
}
