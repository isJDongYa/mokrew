// @ts-nocheck
import { discoverOoxmlDigitalSignatureParts } from '@mokrew/document/opc/ooxml/packageModel';
import { removeOoxmlDigitalSignatures } from '@mokrew/document/opc/ooxml/digitalSignatures';
import { editPptxCustomProperty } from './customProperties.js';
import { applyPptxAstCommand } from './presentationMutations.js';
import { retainPptxNodeIdentities } from '../ast/nodeIdentity.js';
import { pruneUnusedPictureFillAssets } from '../ast/pictureFills.js';
import { pruneUnusedPptxTextPictures } from '../ast/textPictureAssets.js';
import { pruneUnusedPptxMediaAssets } from '../ast/mediaResources.js';
import { editPptxMediaResource, isPptxMediaResourceEdit } from './mediaResources.js';
import { editPptxShapePictureFill } from './shapePictureFill.js';
import { parsePptxPresentationAst } from '../parser/presentation.js';
import { materializePptxPresentationAst } from '../compiler/presentationMaterializer.js';
import { importPptxAstSlides } from './importSlides.js';
import { editPptxSlideDesign, pptxSlideDesignCommands } from './slideDesign.js';
import { editPptxShapeGroups, pptxGroupCommands } from './groupShapes.js';
import { pastePptxShapes, pptxShapeClipboardCommands } from './shapeClipboard.js';
import { insertPptxDrawing, isPptxDrawingInsertion } from './insertDrawing.js';
import { editPptxChartSource, isPptxChartSourceEdit } from './chartSource.js';
import { editPptxMergeShapes } from './mergeShapes.js';
import { editPptxConnectorAnchors, isPptxConnectorAnchorEdit } from './connectorAnchors.js';
import { editPptxShapeGeometry } from './shapeAdjustment.js';
import { editPptxMath, pptxMathCommands } from './math.js';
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
    const next = applyOne(working, nested, options);
    const assets = pruneUnusedPptxMediaAssets(pruneUnusedPptxTextPictures(pruneUnusedPictureFillAssets(next.ast)));
    working = { ...next, ast: retainPptxNodeIdentities(working.ast, assets) };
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
  if (isPptxMediaResourceEdit(command.kind)) {
    const edited = editPptxMediaResource(working.ast, command);
    if (!edited) return { ...working, result: legacyChangeResult(command, []) };
    const before = materializePptxPresentationAst(working.ast, working.sourceEntries);
    const next = pruneUnusedPptxMediaAssets(edited.ast);
    const entries = materializePptxPresentationAst(next, working.sourceEntries);
    validatePptxPackageForSave(entries);
    const changedParts = changedArchiveParts(before, entries);
    const removed = new Set(changedParts.filter(part => !entries.has(part)));
    const ast = removed.size ? Object.freeze({
      ...next,
      resourcePaths: Object.freeze(next.resourcePaths.filter(path => !removed.has(path))),
      resourceMimeTypes: Object.freeze(Object.fromEntries(Object.entries(next.resourceMimeTypes).filter(([path]) => !removed.has(path)))),
    }) : next;
    return { ...working, ast, result: { ...edited, changedParts } };
  }
  if (command.kind === 'presentation.setShapePictureFill') {
    const edited = editPptxShapePictureFill(working.ast, command);
    if (!edited) return { ...working, result: legacyChangeResult(command, []) };
    const before = materializePptxPresentationAst(working.ast, working.sourceEntries);
    const entries = materializePptxPresentationAst(edited.ast, working.sourceEntries);
    validatePptxPackageForSave(entries);
    return { ...working, ast: edited.ast, result: { ...edited, changedParts: changedArchiveParts(before, entries) } };
  }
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
  if (command.kind === 'presentation.importSlides' || pptxShapeClipboardCommands.has(command.kind)
      || pptxSlideDesignCommands.has(command.kind) || pptxGroupCommands.has(command.kind)
      || isPptxDrawingInsertion(command.kind) || isPptxPictureResourceEdit(command.kind)
      || pptxMathCommands.has(command.kind) || command.kind === 'presentation.setShapeAdjustment' || command.kind === 'presentation.setShapePathPoint' || command.kind === 'presentation.mergeShapes') {
    const edit = command.kind === 'presentation.importSlides' ? importPptxAstSlides
      : pptxShapeClipboardCommands.has(command.kind) ? pastePptxShapes
        : pptxGroupCommands.has(command.kind) ? editPptxShapeGroups
          : isPptxDrawingInsertion(command.kind) ? insertPptxDrawing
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
    const edited = editPptxCustomProperty(working.ast, command);
    if (!edited) return { ...working, result: legacyChangeResult(command, []) };
    const before = materializePptxPresentationAst(working.ast, working.sourceEntries);
    const entries = materializePptxPresentationAst(edited.ast, working.sourceEntries);
    validatePptxPackageForSave(entries);
    return {
      ...working, ast: edited.ast,
      result: { ...edited, changedParts: changedArchiveParts(before, entries) },
    };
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
  let native = applyPptxAstCommand(working.ast, command, { ...options, sourceEntries: localEntries });
  if (!native && command.kind === 'presentation.duplicateSlide') {
    localEntries = materializePptxPresentationAst(working.ast, localEntries);
    native = applyPptxAstCommand(parsePptxPresentationAst(localEntries), command, options);
  }
  if (native) {
    const validationEntries = materializePptxPresentationAst(native.ast, localEntries);
    validatePptxPackageForSave(validationEntries);
    const result = native.textRelationshipsRemoved || native.reportChangedParts ? Object.freeze({
      ...native,
      changedParts: Object.freeze(changedArchiveParts(
        materializePptxPresentationAst(working.ast, localEntries), validationEntries,
      )),
    }) : native;
    return {
      ast: native.ast,
      sourceEntries: localEntries,
      fallbackCount: working.fallbackCount,
      result,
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
