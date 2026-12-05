// @ts-nocheck
import { discoverOoxmlDigitalSignatureParts } from '@mokrew/document/opc/ooxml/packageModel';
import { removeOoxmlDigitalSignatures } from '@mokrew/document/opc/ooxml/digitalSignatures';
import { applyOoxmlCustomPropertyCommand } from '@mokrew/document/opc/ooxml/properties';
import { applyPptxAstCommand } from './presentationMutations.js';
import { parsePptxPresentationAst } from '../parser/presentation.js';
import { materializePptxPresentationAst } from '../compiler/presentationMaterializer.js';
import { importPptxAstSlides } from './importSlides.js';
import { editPptxSlideDesign, pptxSlideDesignCommands } from './slideDesign.js';
import { editPptxShapeGroups, pptxGroupCommands } from './groupShapes.js';
import { pastePptxShapes, pptxShapeClipboardCommands } from './shapeClipboard.js';
import { insertPptxDrawing, isPptxDrawingInsertion } from './insertDrawing.js';
import { editPptxChartSource, isPptxChartSourceEdit } from './chartSource.js';
import { editPptxMergeShapes } from './mergeShapes.js';
import { editPptxInteractiveAnimation, isPptxInteractiveAnimationEdit } from './interactiveAnimations.js';
import { editPptxConnectorAnchors, isPptxConnectorAnchorEdit } from './connectorAnchors.js';
import { editPptxShapeGeometry } from './shapeAdjustment.js';
import { editPptxMath, pptxMathCommands } from './math.js';
import { editPptxTextRange, pptxTextRangeCommands } from './textRange.js';
import { editPptxPictureResource, isPptxPictureResourceEdit } from './imageProperties.js';
import { applyPptxTransitionSoundEdit } from '../presentation/editorTextTransition.js';
import { applyPptxModernCommentEdit, pptxModernCommentCommands } from '../presentation/modernComments.js';
import { applyPptxCommand } from '../presentation/commandProtocol.js';
import { validatePptxPackageForSave } from '../presentation/validation.js';
import { applyPptxEraseInkEdit } from '../presentation/slideInk.js';

/** Prepares a candidate from a committed snapshot. The caller publishes it only after the entire batch succeeds. */
export function applyPptxTransaction(snapshot, command, options = {}, baseRevision) {
  if (baseRevision !== undefined && baseRevision !== snapshot.revision) {
    throw new Error('PPTX AST revision is stale; read the current document version before editing');
  }
  if (command.kind !== 'document.removeDigitalSignatures'
      && discoverOoxmlDigitalSignatureParts(snapshot.sourceEntries).length > 0) {
    throw new Error('This OOXML package is digitally signed and is read-only until its signatures are explicitly removed');
  }
  const commands = command.kind === 'document.batch' ? validateDocumentBatch(command) : [command];
  let working = { ast: snapshot.ast, sourceEntries: snapshot.sourceEntries, fallbackCount: snapshot.legacyFallbackCount ?? 0 };
  const results = [];
  for (const nested of commands) {
    working = applyOne(working, nested, options);
    results.push(working.result);
  }
  return Object.freeze({
    ast: working.ast,
    sourceEntries: working.sourceEntries,
    legacyFallbackCount: working.fallbackCount,
    result: mergeChangeResults(command, results),
  });
}

function applyOne(working, command, options) {
  if (command.kind === 'presentation.eraseInk') {
    const entries = materializePptxPresentationAst(working.ast, working.sourceEntries);
    const before = new Map(entries);
    applyPptxEraseInkEdit(entries, command);
    validatePptxPackageForSave(entries);
    const result = legacyChangeResult(command, changedArchiveParts(before, entries));
    return { ast: parsePptxPresentationAst(entries), sourceEntries: entries, fallbackCount: working.fallbackCount, result };
  }
  if (isPptxChartSourceEdit(command.kind)) {
    const edited = editPptxChartSource(materializePptxPresentationAst(working.ast, working.sourceEntries), working.ast, command);
    return edited.result.changed ? {
      ast: edited.ast, sourceEntries: edited.entries, fallbackCount: working.fallbackCount, result: edited.result,
    } : { ...working, result: edited.result };
  }
  if (isPptxConnectorAnchorEdit(working.ast, command)) {
    const { ast, changes } = editPptxConnectorAnchors(working.ast, command);
    if (changes.length) validatePptxPackageForSave(materializePptxPresentationAst(ast, working.sourceEntries));
    return { ...working, ast, result: mergeChangeResults(command, changes) };
  }
  if (isPptxInteractiveAnimationEdit(working.ast,command)) {
    const edited = editPptxInteractiveAnimation(materializePptxPresentationAst(working.ast,working.sourceEntries),working.ast,command);
    if (edited) return { ast:edited.ast,sourceEntries:edited.entries,fallbackCount:working.fallbackCount,result:edited.result };
  }
  if (command.kind === 'presentation.importSlides' || pptxShapeClipboardCommands.has(command.kind)
      || pptxSlideDesignCommands.has(command.kind) || pptxGroupCommands.has(command.kind)
      || isPptxDrawingInsertion(command.kind) || pptxTextRangeCommands.has(command.kind) || isPptxPictureResourceEdit(command.kind)
      || pptxMathCommands.has(command.kind) || command.kind === 'presentation.setShapeAdjustment' || command.kind === 'presentation.setShapePathPoint' || command.kind === 'presentation.mergeShapes') {
    const edit = command.kind === 'presentation.importSlides' ? importPptxAstSlides
      : pptxShapeClipboardCommands.has(command.kind) ? pastePptxShapes
        : pptxGroupCommands.has(command.kind) ? editPptxShapeGroups
          : isPptxDrawingInsertion(command.kind) ? insertPptxDrawing
            : pptxTextRangeCommands.has(command.kind) ? editPptxTextRange
              : isPptxPictureResourceEdit(command.kind) ? editPptxPictureResource
                : pptxMathCommands.has(command.kind) ? editPptxMath
                  : command.kind === 'presentation.setShapeAdjustment' || command.kind === 'presentation.setShapePathPoint'
                    ? editPptxShapeGeometry : command.kind === 'presentation.mergeShapes' ? editPptxMergeShapes : editPptxSlideDesign;
    const result = edit(materializePptxPresentationAst(working.ast, working.sourceEntries), working.ast, command);
    return {
      ast: result.ast,
      sourceEntries: result.entries,
      fallbackCount: working.fallbackCount,
      result: result.result,
    };
  }
  if (pptxModernCommentCommands.has(command.kind)) {
    const entries = materializePptxPresentationAst(working.ast, working.sourceEntries);
    const before = cloneEntries(entries);
    applyPptxModernCommentEdit(entries, command, options);
    validatePptxPackageForSave(entries);
    const result = legacyChangeResult(command, changedArchiveParts(before, entries));
    return { ast: parsePptxPresentationAst(entries), sourceEntries: entries, fallbackCount: working.fallbackCount, result };
  }
  if (command.kind === 'presentation.setCustomProperty') {
    const entries = materializePptxPresentationAst(working.ast, working.sourceEntries);
    const receipt = applyOoxmlCustomPropertyCommand(entries, command);
    const result = legacyChangeResult(command, receipt.changedParts);
    if (!receipt.changed) return { ...working, result };
    validatePptxPackageForSave(entries);
    return { ast: parsePptxPresentationAst(entries), sourceEntries: entries, fallbackCount: working.fallbackCount, result };
  }
  if (command.kind === 'presentation.setSlideTransitionSound') {
    const entries = materializePptxPresentationAst(working.ast, working.sourceEntries);
    const before = new Map(entries);
    applyPptxTransitionSoundEdit(entries, command);
    const result = legacyChangeResult(command, changedArchiveParts(before, entries));
    if (!result.changed) return { ...working, result };
    validatePptxPackageForSave(entries);
    return { ast: parsePptxPresentationAst(entries), sourceEntries: entries, fallbackCount: working.fallbackCount, result };
  }
  if (command.kind === 'document.removeDigitalSignatures') {
    const entries = materializePptxPresentationAst(working.ast, working.sourceEntries);
    const before = cloneEntries(entries);
    removeOoxmlDigitalSignatures(entries);
    const changedParts = changedArchiveParts(before, entries);
    return {
      ast: parsePptxPresentationAst(entries),
      sourceEntries: entries,
      fallbackCount: working.fallbackCount,
      result: legacyChangeResult(command, changedParts),
    };
  }
  let localEntries = working.sourceEntries;
  let native = applyPptxAstCommand(working.ast, command, options);
  if (!native && command.kind === 'presentation.duplicateSlide') {
    localEntries = materializePptxPresentationAst(working.ast, localEntries);
    native = applyPptxAstCommand(parsePptxPresentationAst(localEntries), command, options);
  }
  if (native) {
    const validationEntries = materializePptxPresentationAst(native.ast, localEntries);
    validatePptxPackageForSave(validationEntries);
    return {
      ast: native.ast,
      sourceEntries: localEntries,
      fallbackCount: working.fallbackCount,
      result: native,
    };
  }
  const entries = materializePptxPresentationAst(working.ast, working.sourceEntries);
  const before = cloneEntries(entries);
  applyPptxCommand(entries, command, options);
  validatePptxPackageForSave(entries);
  const changedParts = changedArchiveParts(before, entries);
  return {
    ast: parsePptxPresentationAst(entries),
    sourceEntries: entries,
    fallbackCount: working.fallbackCount + 1,
    result: legacyChangeResult(command, changedParts),
  };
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
    inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }),
  });
}

function mergeChangeResults(command, results) {
  const changed = results.filter((result) => result.changed);
  if (changed.length === 0) {
    return Object.freeze({
      changed: false,
      changedParts: Object.freeze([]),
      changedNodeIds: Object.freeze([]),
      structuralChanges: Object.freeze([]),
      inverse: Object.freeze({ kind: 'document.batch', commands: Object.freeze([]) }),
    });
  }
  const unique = (values) => Object.freeze([...new Set(values)]);
  return Object.freeze({
    changed: true,
    changedParts: unique(changed.flatMap(({ changedParts = [] }) => changedParts)),
    changedNodeIds: unique(changed.flatMap(({ changedNodeIds = [] }) => changedNodeIds)),
    structuralChanges: Object.freeze(changed.flatMap(({ structuralChanges = [] }) => structuralChanges)),
    inverse: command.kind === 'document.batch' || changed.length > 1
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
