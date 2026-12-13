// @ts-nocheck
import { assertPptxEditKind } from '../presentation/commandProtocol.js';
import { editPptxCustomProperty } from './customProperties.js';
import { applyPptxAstCommand } from './presentationMutations.js';
import { retainPptxNodeIdentities } from '../ast/nodeIdentity.js';
import { pruneUnusedPictureFillAssets } from '../ast/pictureFills.js';
import { pruneUnusedPptxTextPictures } from '../ast/textPictureAssets.js';
import { pruneUnusedPptxMediaAssets } from '../ast/mediaResources.js';
import { pruneUnusedPptxAttachmentAssets } from '../ast/attachmentCreation.js';
import { editPptxMediaResource, isPptxMediaResourceEdit } from './mediaResources.js';
import { editPptxShapePictureFill } from './shapePictureFill.js';
import { importPptxAstSlides } from './importSlides.js';
import { editPptxShapeGroups, pptxGroupCommands } from './groupShapes.js';
import { editPptxConnectorAnchors, isPptxConnectorAnchorEdit } from './connectorAnchors.js';
import { planPptxEdit } from './changePlan.js';
import { freezePptxSnapshot } from '../ast/immutable.js';
import { pptxShapeCopyPlacements, pptxShapeNudges } from './nudgeShapes.js';
import { planPptxPictureBatch } from './pictureBatch.js';
import { editPptxTransitionSound } from './transitionSound.js';

/** Prepares a candidate from a committed snapshot. The caller publishes it only after the entire batch succeeds. */
export function applyPptxTransaction(snapshot, command, options = {}, baseRevision) {
  if (baseRevision !== undefined && baseRevision !== snapshot.revision) {
    throw new Error('PPTX AST revision is stale; read the current document version before editing');
  }
  if (!command || typeof command !== 'object' || Array.isArray(command) || typeof command.kind !== 'string') {
    throw new TypeError('A PPTX edit must be a command object');
  }
  if (command.kind !== 'document.removeDigitalSignatures' && !snapshot.ast.signatureRemoval
      && snapshot.ast.presentation.package.specialParts.signatures.length > 0) {
    throw new Error('This OOXML package is digitally signed and is read-only until its signatures are explicitly removed');
  }
  // Keep caller-owned objects out of both the published snapshot and its undo records.
  command = structuredClone(command);
  const commands = command.kind === 'document.batch' ? validateDocumentBatch(command) : [command];
  const isFinal = ast => ast.presentation.package.properties.custom.some(
    property => property.name === '_MarkAsFinal' && property.value === true);
  const resume = command.kind === 'presentation.setCustomProperty'
    && command.name === '_MarkAsFinal' && command.remove === true && !options.derived;
  let working = { ast: snapshot.ast, sourceEntries: snapshot.sourceEntries };
  const results = [];
  for (const nested of commands) {
    assertPptxEditKind(nested.kind);
    if (isFinal(working.ast) && !resume && command.kind !== 'document.removeDigitalSignatures') {
      throw new Error('文稿已定稿，请先单独恢复编辑。');
    }
    options.signal?.throwIfAborted();
    const next = applyOne(working, nested, options);
    working = next;
    results.push(working.result);
  }
  const previous = new Map(snapshot.ast.presentation.slides.map(slide => [slide.id, slide]));
  const affectedSlideIds = [];
  for (const slide of working.ast.presentation.slides) {
    if (previous.get(slide.id) !== slide) affectedSlideIds.push(slide.id);
    previous.delete(slide.id);
  }
  const oldPaths = new Set(snapshot.ast.resourcePaths);
  const newPaths = new Set(working.ast.resourcePaths);
  return Object.freeze({
    ast: freezePptxSnapshot(working.ast),
    sourceEntries: working.sourceEntries,
    legacyFallbackCount: 0,
    result: freezePptxSnapshot({
      ...mergeChangeResults(command, results),
      baseRevision: snapshot.revision,
      affectedSlideIds: [...affectedSlideIds, ...previous.keys()],
      resourceChanges: {
        added: [...newPaths].filter(path => !oldPaths.has(path)),
        removed: [...oldPaths].filter(path => !newPaths.has(path)),
      },
    }),
  });
}

function applyOne(working, command, options) {
  if (command.kind === 'presentation.processPictures') {
    const planned = planPptxPictureBatch(working.ast, working.sourceEntries, command);
    let current = working;
    const changes = [];
    for (const edit of planned) {
      current = applyOne(current, edit, options);
      changes.push(current.result);
    }
    return { ...current, result: mergeChangeResults(command, changes) };
  }
  if (command.kind === 'presentation.nudgeShapes') {
    let current = working;
    const changes = [];
    for (const move of pptxShapeNudges(working.ast, command)) {
      current = applyOne(current, move, options);
      changes.push(current.result);
    }
    return { ...current, result: mergeChangeResults(command, changes) };
  }
  if (command.kind === 'presentation.duplicateShapes') {
    let current = working;
    const changes = [];
    for (const { shapeId, bounds } of pptxShapeCopyPlacements(working.ast, command)) {
      current = applyOne(current, { kind: 'presentation.duplicateShape', slideId: command.slideId, shapeId },
        { ...options, copyBounds: bounds });
      changes.push(current.result);
    }
    return { ...current, result: mergeChangeResults(command, changes) };
  }
  const native = editSnapshot(working, command, options);
  if (!native?.changed) return { ...working, result: mergeChangeResults(command, []) };
  const assets = pruneUnusedPptxMediaAssets(pruneUnusedPptxTextPictures(pruneUnusedPictureFillAssets(native.ast)));
  const candidate = retainPptxNodeIdentities(working.ast, pruneUnusedPptxAttachmentAssets(assets));
  const { ast, changedParts } = planPptxEdit(working.ast, candidate, command, native);
  return { ...working, ast, result: { ...native, changedParts } };
}

function editSnapshot({ ast, sourceEntries }, command, options) {
  if (isPptxMediaResourceEdit(command.kind)) return editPptxMediaResource(ast, command);
  if (command.kind === 'presentation.setShapePictureFill') return editPptxShapePictureFill(ast, command);
  if (isPptxConnectorAnchorEdit(ast, command)) {
    const applied = editPptxConnectorAnchors(ast, command);
    return { ast: applied.ast, ...mergeChangeResults(command, applied.changes) };
  }
  if (command.kind === 'presentation.importSlides') {
    const imported = importPptxAstSlides(sourceEntries, ast, command);
    return { ...imported.result, ast: imported.ast };
  }
  if (command.kind === 'presentation.setCustomProperty') return editPptxCustomProperty(ast, command);
  if (command.kind === 'document.removeDigitalSignatures') {
    if (ast.signatureRemoval) return;
    const signatures = ast.presentation.package.specialParts.signatures;
    if (!signatures.length) return;
    const { presentation } = ast;
    const pkg = presentation.package;
    return {
      changed: true,
      ast: { ...ast, signatureRemoval: true, presentation: { ...presentation, package: {
        ...pkg, specialParts: { ...pkg.specialParts, signatures: [] },
      } } },
      changedParts: signatures, changedNodeIds: ['pptx:presentation:package-signatures'],
      inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }),
    };
  }
  if (command.kind === 'presentation.setSlideTransitionSound') return editPptxTransitionSound(ast, command);
  if (pptxGroupCommands.has(command.kind)) return editPptxShapeGroups(ast, command);
  const result = applyPptxAstCommand(ast, command, { ...options, sourceEntries });
  if (!result) throw new Error(`PPTX does not support edit command ${command.kind}`);
  return result;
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
