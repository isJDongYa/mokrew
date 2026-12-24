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
import { omitUndefined, optionalField, itemAt, isList } from '@mokrew/contracts/field-values';
import { isPresentationTable } from '../presentationTypes.js';
import type { PresentationDrawing, PresentationEdit, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import { refreshPptxSlideNumbers } from './textRange.js';
import { isCellKey, tableIdentity } from '../ast/tableIdentity.js';
import { assertPptxEditKind } from '../presentation/commandProtocol.js';
import { editCustomXmlMetadata } from './customXmlMetadata.js';
import { editPptxExtendedProperty } from './extendedProperties.js';
import { editPptxCustomProperty } from './customProperties.js';
import { applyPptxAstCommand } from './presentationMutations.js';
import { changedPptxPagesInPlace, retainPptxNodeIdentities } from '../ast/nodeIdentity.js';
import { pruneUnusedPictureFillAssets } from '../ast/pictureFills.js';
import { pruneUnusedPptxTextPictures } from '../ast/textPictureAssets.js';
import { pruneUnusedPptxMediaAssets } from '../ast/mediaResources.js';
import { pruneUnusedPptxAttachmentAssets } from '../ast/attachmentCreation.js';
import { editPptxMediaResource, isPptxMediaResourceEdit } from './mediaResources.js';
import { editPptxShapePictureFill } from './shapePictureFill.js';
import { importPptxAstSlides } from './importSlides.js';
import { editPptxShapeGroups, pptxGroupCommands } from './groupShapes.js';
import { editPptxConnectorAnchors, isPptxConnectorAnchorEdit } from './connectorAnchors.js';
import { revisePptxDrawings } from '../ast/drawingRevision.js';
import { shiftParagraphTiming } from './interactiveAnimations.js';
import { planPptxEdit } from './changePlan.js';
import { freezePptxSnapshot, isSealedPptxSnapshot } from '../ast/immutable.js';
import { applyPptxPictureCarousel } from './pictureCarousel.js';
import { planPptxDrawingCopies, retainedDrawingOwner } from './duplicateShape.js';
import { pptxShapeCopyPlacements, pptxShapeNudges, pptxNestedShapeTranslation } from './nudgeShapes.js';
import { pictureReplacementEdits } from './pictureSources.js';
import { planPptxPictureBatch } from './pictureBatch.js';
import { editPptxTransitionSound } from './transitionSound.js';

export type Draft = { ast: PresentationSnapshot; sourceEntries: import('@mokrew/document/opc/ooxml/index').OoxmlArchiveEntries };
export type TransactionSnapshot = Draft & { revision: number };
export type ClipboardEntry = ReturnType<import('../drawingClipboard.js').PptxDrawingClipboard['read']> |
  ReturnType<import('../slideClipboard.js').PptxSlideClipboard['prepared']>;
export type TransactionOptions = {
  derived?: boolean; dryRun?: boolean; recovering?:boolean; signal?:AbortSignal;
  copyPlan?: ReturnType<typeof planPptxDrawingCopies>; copyBounds?: PresentationDrawing['bounds'];
  allocateModification?: Parameters<typeof revisePptxDrawings>[2];
  allocateTableTrack?: typeof import('../presentation/tableTracks.js').allocatePptxTableTrackId;
  resolveClipboard?: (command:PresentationEdit) => ClipboardEntry;
  clipboardFragment?: ClipboardEntry['fragment'];
};
type Change = import('./changePlan.js').EditChange & {changed:boolean; inverse?: PresentationEdit; reportChangedParts?:boolean};
type TransactionStep = Draft & {result:Change; affectedSlideIds?: string[]};

/** Prepares a candidate from a committed snapshot. The caller publishes it only after the entire batch succeeds. */
export function applyPptxTransaction(snapshot: TransactionSnapshot, command: PresentationEdit, options: TransactionOptions = {}, baseRevision: number | undefined) {
  if (baseRevision !== undefined && baseRevision !== snapshot.revision) {
    throw new Error('PPTX AST revision is stale; read the current document version before editing');
  }
  if (!command || typeof command !== 'object' || isList(command) || typeof command.kind !== 'string') {
    throw new TypeError('A PPTX edit must be a command object');
  }
  if (command.kind !== 'document.removeDigitalSignatures' && !snapshot.ast.signatureRemoval
      && snapshot.ast.presentation.package.specialParts.signatures.length > 0) {
    throw new Error('This OOXML package is digitally signed and is read-only until its signatures are explicitly removed');
  }
  if (snapshot.ast.identityConflicts?.length) throw new Error(snapshot.ast.identityConflicts[0]?.message);
  // Keep caller-owned objects out of both the published snapshot and its undo records.
  command = structuredClone(command);
  const commands = command.kind === 'document.batch' ? validateDocumentBatch(command) : [command];
  const isFinal = (ast: PresentationSnapshot) => ast.presentation.package.properties.custom.some(
    (property) => property.name === '_MarkAsFinal' && property.value === true);
  const resume = command.kind === 'presentation.setCustomProperty'
    && command.name === '_MarkAsFinal' && command.remove === true && !options.derived;
  let working: Draft & {affectedSlideIds?:string[]} = { ast: snapshot.ast, sourceEntries: snapshot.sourceEntries };
  const results: Change[] = [];
  const visibilityBatch = commands.length > 1 && commands.every(c => c.kind === 'presentation.setSlideHidden') &&
    isSealedPptxSnapshot(snapshot.ast) && !snapshot.ast.retiredIdentities.slides.length &&
    !Object.keys(snapshot.ast.retiredIdentities.shapes).length;
  for (const nested of commands) {
    if (!nested.kind) throw new TypeError('Missing PPTX command kind');
    assertPptxEditKind(nested.kind);
    if (nested.expectedTarget !== undefined) verifyTarget(working.ast, nested);
    if (isFinal(working.ast) && !resume && command.kind !== 'document.removeDigitalSignatures') {
      throw new Error('文稿已定稿，请先单独恢复编辑。');
    }
    options.signal?.throwIfAborted();
    const next = applyOne(working, resolveCellKeys(working.ast, nested), options, command.kind !== 'document.batch',
      visibilityBatch && working.ast !== snapshot.ast);
    working = next;
    results.push(next.result);
  }
  let affectedSlideIds = working.affectedSlideIds ?? changedPptxPagesInPlace(snapshot.ast, working.ast);
  if (!affectedSlideIds && working.ast.presentation.slides !== snapshot.ast.presentation.slides) {
    const refreshed = refreshPptxSlideNumbers(snapshot.ast, working.ast, working.sourceEntries, options.signal);
    if (refreshed.changes.length) {
      working = { ...working, ast: refreshed.ast };
      results.push(...refreshed.changes);
    }
  }
  if (!affectedSlideIds) {
    const previous = new Map(snapshot.ast.presentation.slides.map((slide: PresentationSlide) => [slide.id, slide]));
    affectedSlideIds = [];
    for (const slide of working.ast.presentation.slides) {
      if (previous.get(slide.id) !== slide) affectedSlideIds.push(slide.id);
      previous.delete(slide.id);
    }
    for (const removed of previous.keys()) affectedSlideIds.push(removed);
  }
  let resourceChanges: {added:string[]; removed:string[]} = {added:[], removed:[]};
  if (snapshot.ast.resourcePaths !== working.ast.resourcePaths) {
    const oldPaths = new Set<string>(snapshot.ast.resourcePaths);
    const newPaths = new Set<string>(working.ast.resourcePaths);
    resourceChanges = {
      added: [...newPaths].filter(path => !oldPaths.has(path)),
      removed: [...oldPaths].filter(path => !newPaths.has(path)),
    };
  }
  return Object.freeze({
    ast: freezePptxSnapshot(working.ast),
    sourceEntries: working.sourceEntries,
    operations: commands.flatMap(({ kind }, index) => results[index]?.changed
      ? [{ kind, ordinal: index + 1, changedParts: results[index]?.changedParts ?? [] }] : []),
    result: freezePptxSnapshot({
      ...mergeChangeResults(command, results),
      baseRevision: snapshot.revision,
      affectedSlideIds, resourceChanges,
    }),
  });
}

// Resolve at the point of use, after preceding row and column edits in the
// same batch. Only positional addresses enter the ordered compiler deltas.
function resolveCellKeys(ast: PresentationSnapshot, command: PresentationEdit) {
  const keys = (['cellId', 'startCellId', 'endCellId'] as const).filter(key => isCellKey(command[key]));
  if (!keys.length) return command;
  const slide = ast.presentation.slides.find((s: PresentationSlide) => s.id === command.slideId);
  function locate(shapes: readonly PresentationDrawing[]): PresentationDrawing[] {
    return shapes.flatMap(shape => shape.id === command.shapeId ? [shape] : shape.children ? locate(shape.children) : []);
  }
  const matches = locate(slide?.elements ?? []);
  if (!slide || matches.length !== 1 || !matches[0] || !isPresentationTable(matches[0])) throw new Error('PPTX 表格不存在或身份不唯一。');
  const identity = tableIdentity(slide.id, matches[0]);
  return { ...command, ...Object.fromEntries(keys.map(key => [key, identity.resolve(command[key] ?? '')])) };
}

// Selection locks apply to explicit targets, including descendants. Walk the
// current candidate so a preceding lock change in a batch takes effect now.
const textChanges = new Set([
  'setShapeText', 'setShapeTextCharacters', 'setTableCellText', 'setTableCellCharacters',
  'pasteTableRange', 'replaceTextMatch', 'replaceTextRange', 'formatTextRange', 'clearTextFormatting',
  'insertMath', 'setMathSlot', 'insertTextToken', 'setTextHyperlink', 'setParagraphProperties',
].map(name => 'presentation.' + name));

const structural = new Set(['deleteShape', 'mergeShapes', 'groupShapes', 'ungroupShape', 'ungroupShapes', 'eraseInk'].map(name => 'presentation.' + name));

function checkTargetLocks(ast: PresentationSnapshot, command: PresentationEdit) {
  if (!command.slideId) return;
  const targets = new Set(isList(command.shapeIds) ? command.shapeIds : []);
  if (command.shapeId) targets.add(command.shapeId);
  if (!targets.size) return;
  const slide = ast.presentation.slides.find((s: PresentationSlide) => s.id === command.slideId);
  if (slide && command.kind && structural.has(command.kind)) {
    // A single-result merge keeps the first drawing, its parent, and the
    // original fallback markup. Only the remaining shapes are removed.
    // Fragmentation can duplicate the first owner, so keep its guard.
    const displaced = command.kind === 'presentation.mergeShapes' && command.operation !== 'fragment'
      && command.shapeIds ? command.shapeIds.slice(1) : targets;
    const unsafe = retainedDrawingOwner(ast, slide, displaced);
    if (unsafe) throw new Error('PPTX 保留扩展依赖该对象，无法安全删除或改变层级。' + unsafe.partPath + ' ' + unsafe.name);
  }
  function visit(elements: readonly PresentationDrawing[], groupLock: boolean) {
    for (const shape of elements) {
      const locked = groupLock || shape.locks?.noSelect === true;
      if (targets.has(shape.id)) {
        if (locked && (groupLock || command.kind !== 'presentation.setShapeLocks')) {
          throw new Error('PPTX drawing selection is locked (noSelect): ' + shape.id);
        }
        if (shape.locks?.noTextEdit && textChanges.has(command.kind)) {
          throw new Error('PPTX text editing is locked (noTextEdit): ' + shape.id);
        }
        targets.delete(shape.id);
      }
      if (!targets.size) return;
      if (shape.children) visit(shape.children, locked);
    }
  }
  if (slide) visit(slide.elements, false);
}

// Inspect removed identities on the candidate tree. Grouping and reordering
// preserve child anchors. Deleting a group also removes its descendants.
function retainReviewAnchors(before: PresentationSnapshot, after: PresentationSnapshot, command: PresentationEdit) {
  if (!command.slideId || !structural.has(command.kind)) return;
  const previous = before.presentation.slides.find((s: PresentationSlide) => s.id === command.slideId);
  const slide = after.presentation.slides.find((s: PresentationSlide) => s.id === command.slideId);
  if (!slide?.modernComments?.length || !previous) return;
  const ids = (elements: readonly PresentationDrawing[]) => {
    const result = new Set<string>();
    function visit(nodes: readonly PresentationDrawing[]) {
      for (const shape of nodes) {
        result.add(shape.id);
        if (shape.children) visit(shape.children);
      }
    }
    visit(elements);
    return result;
  };
  const original = ids(previous.elements), remaining = ids(slide.elements);
  const detached = (anchor: unknown): boolean => {
    if (!anchor || typeof anchor !== 'object') return false;
    if ('targets' in anchor && isList(anchor.targets)) return anchor.targets.some(detached);
    return 'shapeId' in anchor && typeof anchor.shapeId === 'string' && original.has(anchor.shapeId) && !remaining.has(anchor.shapeId);
  };
  for (const thread of slide.modernComments) {
    if (detached(thread.anchor) || thread.replies?.some(reply => 'anchor' in reply && detached(reply.anchor))) {
      throw new Error('PPTX 操作会移除批注锚点，请先调整或移除讨论串。' + thread.id);
    }
  }
}

// Only a changed predecessor in this pure batch can supply the validated
// roster. Prove that this step replaced one page without changing its
// identity or touching drawings or resources. Otherwise reconcile normally.
function visibilityPart(before: PresentationSnapshot, after: PresentationSnapshot, command: PresentationEdit) {
  const old = before.presentation.slides, next = after.presentation.slides;
  if (before.source !== after.source || before.presentation.conformance !== after.presentation.conformance ||
      before.resourcePaths !== after.resourcePaths || before.retiredIdentities !== after.retiredIdentities ||
      old.length !== next.length || !Object.isFrozen(old) || !Object.isFrozen(next)) return;
  let part: string | undefined;
  for (let i = 0; i < old.length; i++) {
    const previous = old[i], page = next[i];
    if (previous === page) continue;
    if (!previous || !page || part || !Object.isFrozen(page) || previous.id !== page.id || page.id !== command.slideId ||
        !page.partPath || previous.partPath !== page.partPath || previous.elements !== page.elements ||
        previous.notes !== page.notes || previous.background !== page.background ||
        previous.transition !== page.transition || page.hidden !== command.hidden) return;
    part = page.partPath;
  }
  return part;
}

function applyOne(working: Draft, command: PresentationEdit, options: TransactionOptions, collectAffectedSlides = false, validatedVisibility = false): TransactionStep {
  checkTargetLocks(working.ast, command);
  if (command.kind === 'presentation.replaceImage' && (command.replacementMode !== undefined || command.focalPoint !== undefined)) {
    const { replacementMode, focalPoint, ...replace } = command;
    let current = applyOne(working, replace, options);
    const changes = [current.result];
    for (const edit of pictureReplacementEdits(current.ast, command)) {
      const next = applyOne(current, edit, options);
      current = next;
      changes.push(next.result);
    }
    return { ...current, result: mergeChangeResults(command, changes) };
  }
  if (command.kind === 'presentation.processPictures' && command.mode === 'carousel') {
    let current: Draft = working;
    const changes: Change[] = [];
    const {style, durationMs, repeatTimes, trigger, slideId, shapeIds} = command;
    if (typeof style !== 'string' || durationMs === undefined || repeatTimes === undefined ||
      (trigger !== 'onClick' && trigger !== 'afterPrevious') || !slideId || !shapeIds) throw new RangeError('Invalid picture carousel settings');
    applyPptxPictureCarousel(working.ast, {mode:command.mode,style,durationMs,repeatTimes,trigger,slideId,shapeIds}, edit => {
      const next = applyOne(current, edit, options);
      current = next;
      changes.push(next.result);
      return current.ast;
    });
    return { ...current, result: mergeChangeResults(command, changes) };
  }
  if (command.kind === 'presentation.processPictures') {
    const planned = planPptxPictureBatch(working.ast, working.sourceEntries, {...command,slideId:command.slideId,shapeIds:command.shapeIds});
    let current: Draft = working;
    const changes: Change[] = [];
    for (const edit of planned) {
      const next = applyOne(current, edit, options);
      current = next;
      changes.push(next.result);
    }
    return { ...current, result: mergeChangeResults(command, changes) };
  }
  const {slideId,shapeIds,dx,dy,deltaX,deltaY} = command;
  const moves = command.kind === 'presentation.nudgeShapes' ? pptxShapeNudges(working.ast, {slideId,shapeIds,dx,dy})
    : command.kind === 'presentation.translateShapes' ? pptxNestedShapeTranslation(working.ast, {slideId,shapeIds,deltaX,deltaY}) : undefined;
  if (moves) {
    let current: Draft = working;
    const changes: Change[] = [];
    for (const move of moves) {
      const next = applyOne(current, move, options);
      current = next;
      changes.push(next.result);
    }
    return { ...current, result: mergeChangeResults(command, changes) };
  }
  if (command.kind === 'presentation.duplicateShapes') {
    let current: Draft = working;
    const changes: Change[] = [];
    const placements = pptxShapeCopyPlacements(working.ast, {slideId,shapeIds,dx,dy});
    if (!command.slideId) throw new TypeError('PPTX drawing copy requires a slide ID');
    const copyPlan = planPptxDrawingCopies(working.ast, command.slideId, placements.map(item => item.shapeId));
    for (const { shapeId, bounds } of placements) {
      const next = applyOne(current, { kind: 'presentation.duplicateShape', slideId: command.slideId, shapeId },
        { ...options, copyPlan, copyBounds: bounds });
      current = next;
      changes.push(next.result);
    }
    return { ...current, result: mergeChangeResults(command, changes) };
  }
  const edited = editSnapshot(working,command,options);
  const native = edited && shiftParagraphTiming(working.ast,{...edited,changedNodeIds:edited.changedNodeIds ?? []},command);
  if (!native?.changed) return { ...working, result: mergeChangeResults(command, []) };
  retainReviewAnchors(working.ast,native.ast,command);
  const assets = pruneUnusedPptxMediaAssets(pruneUnusedPptxTextPictures(pruneUnusedPictureFillAssets(native.ast)));
  const pruned = pruneUnusedPptxAttachmentAssets(assets);
  // The first changed command still checks every slide ID and part for
  // uniqueness. Later visibility changes preserve that proof within the batch.
  if (validatedVisibility && pruned === native.ast) {
    const part = visibilityPart(working.ast, pruned, command);
    if (part) return { ...working, ast: pruned, result: { ...native, changedParts: Object.freeze([part]) } };
  }
  const candidate = retainPptxNodeIdentities(working.ast, pruned);
  const revised = revisePptxDrawings(candidate, native.changedNodeIds, options.allocateModification);
  const { ast, changedParts, affectedSlideIds } = planPptxEdit(working.ast, revised, command, native, collectAffectedSlides);
  return omitUndefined({ ...working, ast, affectedSlideIds, result: { ...native, changedParts } });
}

function editSnapshot({ ast, sourceEntries }: Draft, command: PresentationEdit, options: TransactionOptions): (Change & {ast:PresentationSnapshot}) | undefined {
  if (command.clipboardToken !== undefined) {
    if (!options.resolveClipboard) throw new Error('Missing PPTX clipboard');
    const { fragment, sameDocument } = options.resolveClipboard(command);
    command = { ...command, sameDocument };
    options = { ...options, clipboardFragment: fragment };
  }
  if (isPptxMediaResourceEdit(command.kind)) return editPptxMediaResource(ast, command);
  if (command.kind === 'presentation.setShapePictureFill') {
    if (!command.slideId || !command.shapeId) throw new TypeError('Picture fill needs a slide and shape');
    return editPptxShapePictureFill(ast, {slideId:command.slideId,shapeId:command.shapeId,...optionalField('fill', command.fill)});
  }
  if (isPptxConnectorAnchorEdit(ast, command)) {
    const applied = editPptxConnectorAnchors(ast, command);
    return { ast: applied.ast, ...mergeChangeResults(command, applied.changes) };
  }
  if (command.kind === 'presentation.importSlides') {
    const imported = importPptxAstSlides(sourceEntries, ast, command, options.clipboardFragment && 'parts' in options.clipboardFragment ? options.clipboardFragment : undefined);
    return { ...imported.result, ast: imported.ast };
  }
  if (command.kind === 'presentation.setCustomXmlMetadata') return editCustomXmlMetadata(ast, command);
  if (command.kind === 'presentation.setExtendedProperty') return editPptxExtendedProperty(ast, command);
  if (command.kind === 'presentation.setCustomProperty') return editPptxCustomProperty(ast, command, options.recovering);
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

// An optional locator copied from document_read also binds an edit to
// the original parent chain. Re-evaluate it after each preceding batch step.
function verifyTarget(ast: PresentationSnapshot, command: PresentationEdit) {
  const { slideId, shapeId, expectedTarget: locator } = command;
  const mismatch = () => { throw new Error('PPTX 编辑目标的页面、对象或父组已变更，请重新定位。') };
  if (!locator || typeof slideId !== 'string' || typeof shapeId !== 'string' || locator.slideId !== slideId ||
      locator.shapeId !== shapeId || !isList(locator.groupPath) || typeof locator.nodeId !== 'string') return mismatch();
  const pages = ast.presentation.slides.filter((s: PresentationSlide) => s.id === slideId);
  if (pages.length !== 1) mismatch();
  let children = itemAt(pages, 0).elements;
  for (const id of locator.groupPath) {
    const group = children.filter((s) => s.id === id);
    const members = group[0]?.children;
    if (group.length !== 1 || !isList(members)) return mismatch();
    children = members;
  }
  const found = children.filter((s) => s.id === shapeId);
  if (found.length !== 1 || locator.nodeId !== (itemAt(found, 0).meta?.nodeId ?? 'pptx:shape:' + slideId + ':' + shapeId)) mismatch();
}

function validateDocumentBatch(command: PresentationEdit): readonly PresentationEdit[] {
  if (!isList(command.commands)) throw new TypeError('Document batch commands must be an array');
  if (command.commands.length === 0) throw new RangeError('Document batch commands must not be empty');
  if (command.commands.length > 1_000) throw new RangeError('Document batch cannot contain more than 1,000 commands');
  const nestedCommands: readonly PresentationEdit[] = command.commands;
  for (const [index, nested] of nestedCommands.entries()) {
    if (!nested || typeof nested !== 'object' || isList(nested) || typeof nested.kind !== 'string') {
      throw new TypeError(`Document batch command ${index} must be an edit command object`);
    }
    if (nested.kind === 'document.batch') throw new TypeError('Nested document batches are not supported');
    if (nested.kind === 'document.removeDigitalSignatures') throw new TypeError('Digital signature removal must be an explicit standalone command');
  }
  return nestedCommands;
}

function mergeChangeResults(command: PresentationEdit, results: readonly Change[]) {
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
  const unique = (values: readonly string[]) => Object.freeze([...new Set(values)]);
  return Object.freeze({
    changed: true,
    changedParts: unique(changed.flatMap(({ changedParts = [] }) => changedParts)),
    changedNodeIds: unique(changed.flatMap(({ changedNodeIds = [] }) => changedNodeIds)),
    structuralChanges: Object.freeze(changed.flatMap(({ structuralChanges = [] }) => structuralChanges)),
    ...optionalField('inverse', command.kind === 'document.batch' || changed.length > 1
      ? Object.freeze({ kind: 'document.batch', commands: Object.freeze(changed.flatMap(({ inverse }) => inverse ? [inverse] : []).reverse()) })
      : changed[0]?.inverse),
  });
}
