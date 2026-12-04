// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/session.mjs
import { createCipheriv, createDecipheriv, createHash, createHmac, randomBytes, timingSafeEqual } from 'node:crypto';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { nextDocumentGuid } from '@mokrew/document/opc/opc/documentIdentifier';
import { readOoxmlArchive, writeOoxmlArchive } from '@mokrew/document/opc/opc/package';
import { discoverOoxmlDigitalSignatureParts } from '@mokrew/document/opc/ooxml/packageModel';
import { removeOoxmlDigitalSignatures } from '@mokrew/document/opc/ooxml/digitalSignatures';
import { applyOoxmlCustomPropertyCommand } from '@mokrew/document/opc/ooxml/properties';
import { decryptOfficeOpenXmlPackage, encryptOfficeOpenXmlPackage } from '@mokrew/document/opc/ooxml/encryption';
import { normalizePartPath } from '@mokrew/document/opc/projection/pathUtils';
import {
  applyPptxAstCommand,
  parsePptxPresentationAst,
  projectPptxPresentationAst,
} from './ast/presentationAst.js';
import { materializePptxPresentationAst } from './ast/presentationMaterializer.js';
import { inspectPptxTimingAst } from './ast/timingStructure.js';
import { importPptxAstSlides } from './ast/importSlides.js';
import { editPptxSlideDesign, pptxSlideDesignCommands } from './ast/slideDesign.js';
import { editPptxShapeGroups, pptxGroupCommands } from './ast/groupShapes.js';
import { capturePptxShapes, pastePptxShapes, pptxShapeClipboardCommands } from './ast/shapeClipboard.js';
import { insertPptxDrawing, isPptxDrawingInsertion } from './ast/insertDrawing.js';
import { editPptxChartSource, isPptxChartSourceEdit } from './ast/chartSource.js';
import { editPptxMergeShapes } from './ast/mergeShapes.js';
import { editPptxInteractiveAnimation, isPptxInteractiveAnimationEdit } from './ast/interactiveAnimations.js';
import { editPptxConnectorAnchors, isPptxConnectorAnchorEdit } from './ast/connectorAnchors.js';
import { editPptxShapeGeometry } from './ast/shapeAdjustment.js';
import { editPptxMath, pptxMathCommands } from './ast/math.js';
import { editPptxTextRange, pptxTextRangeCommands } from './ast/textRange.js';
import { editPptxPictureResource, isPptxPictureResourceEdit } from './ast/imageProperties.js';
import { previewPptxSvgPaint } from './presentation/editorShapesMedia.js';
import { isPptxPreviewFontMime, readPptxEmbeddedFont } from './presentation/embeddedFonts.js';
import { applyPptxTransitionSoundEdit } from './presentation/editorTextTransition.js';
import { applyPptxModernCommentEdit, pptxModernCommentCommands } from './presentation/modernComments.js';
import { applyPptxCommand } from './presentation/commandProtocol.js';
import { validatePptxPackageForSave } from './presentation/validation.js';
import { applyPptxEraseInkEdit } from './presentation/slideInk.js';
import { previewPptxDependencies } from './presentation/dependencyBundle.js';
import { inspectPptxSourceEntries, validatePptxSchema } from './presentation/packageInspection.js';

const officeCryptography = { createCipheriv, createDecipheriv, createHash, createHmac, timingSafeEqual };
const officeEntropy = { bytes: randomBytes };

export function createPptxDocumentSession(filePath, input, options = {}) {
  if (!/\.(?:pptx|pptm|potx|potm|ppsx|ppsm)$/iu.test(filePath)) throw new Error('PPTX document session requires a PowerPoint OOXML file');
  const sourcePhysicalEntries = [];
  let sourceEntries = readOoxmlArchive(input, {}, entry => sourcePhysicalEntries.push(entry));
  validatePptxPackageForSave(sourceEntries);
  let documentAst = parsePptxPresentationAst(sourceEntries);
  const initialAst = documentAst;
  const initialEntries = sourceEntries;
  let history = [];
  let cursor = 0;
  let cleanCursor = 0;
  let legacyFallbackCount = 0;
  let digitalSignatureParts = discoverOoxmlDigitalSignatureParts(sourceEntries);
  const sourceSigned = digitalSignatureParts.length > 0;
  let savedSigned = sourceSigned;
  let encryptedSource = options.encryptedSource === true;
  const sessionId = `pptx:${nextDocumentGuid()}`;
  const sourceDigest = sha256Hex(input);

  const snapshot = () => Object.freeze({ ast: documentAst, sourceEntries, legacyFallbackCount });
  const restore = (value) => {
    documentAst = value.ast;
    sourceEntries = value.sourceEntries;
    legacyFallbackCount = value.legacyFallbackCount;
    digitalSignatureParts = discoverOoxmlDigitalSignatureParts(sourceEntries);
  };
  const state = () => Object.freeze({
    id: sessionId,
    filePath,
    format: 'pptx',
    sourceHash: sourceDigest,
    revision: cursor,
    dirty: cursor !== cleanCursor,
    canUndo: cursor > 0,
    canRedo: cursor < history.length,
    nativeAst: true,
    legacyFallbackCount,
  });
  const materializedEntries = () => materializePptxPresentationAst(documentAst, sourceEntries);
  const serializePackage = () => {
    if (documentAst === initialAst && sourceEntries === initialEntries) return Buffer.from(input);
    const entries = materializedEntries();
    validatePptxPackageForSave(entries);
    return writeOoxmlArchive(entries);
  };
  const applyOne = (working, command) => {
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
    if (isPptxConnectorAnchorEdit(working.ast,command)) {
      const edited = editPptxConnectorAnchors(materializePptxPresentationAst(working.ast,working.sourceEntries),working.ast,command);
      return { ast:edited.ast,sourceEntries:edited.entries,fallbackCount:working.fallbackCount,result:edited.result };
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
  };
  const execute = (command) => {
    const commands = command.kind === 'document.batch' ? validateDocumentBatch(command) : [command];
    let working = { ast: documentAst, sourceEntries, fallbackCount: legacyFallbackCount };
    const results = [];
    for (const nested of commands) {
      working = applyOne(working, nested);
      results.push(working.result);
    }
    return { working, result: mergeChangeResults(command, results) };
  };
  const mutate = (command, { derived = false } = {}) => {
    if (command.kind !== 'document.removeDigitalSignatures' && digitalSignatureParts.length > 0) {
      throw new Error('This OOXML package is digitally signed and is read-only until its signatures are explicitly removed');
    }
    const before = snapshot();
    const historyBefore = derived ? [...history] : undefined;
    const { working, result } = execute(command);
    if (!result.changed) {
      return Object.freeze({ ...result, revision: cursor, ...(derived ? { rollback: () => undefined } : {}) });
    }
    documentAst = working.ast;
    sourceEntries = working.sourceEntries;
    legacyFallbackCount = working.fallbackCount;
    digitalSignatureParts = discoverOoxmlDigitalSignatureParts(sourceEntries);
    if (!derived) {
      history = history.slice(0, cursor);
      history.push(Object.freeze({ before, after: snapshot(), command, result }));
      cursor += 1;
      return Object.freeze({ ...result, revision: cursor });
    }
    let active = true;
    return Object.freeze({
      ...result,
      revision: cursor,
      rollback() {
        if (!active) return;
        active = false;
        restore(before);
        history = historyBefore;
      },
    });
  };
  const preview = (previewOptions = {}) => {
    const entries = materializedEntries();
    if (previewOptions.view === 'presentation-timing-structure') {
      const slide = documentAst.presentation.slides.find(({ id }) => id === previewOptions.slideId);
      if (!slide) throw new Error('PPTX slide was not found: ' + previewOptions.slideId);
      return inspectPptxTimingAst(entries, slide.partPath, previewOptions);
    }
    if (previewOptions.view === 'shape-clipboard') return capturePptxShapes(entries, documentAst, previewOptions);
    if (previewOptions.view === 'svg-paint') return previewPptxSvgPaint(entries, previewOptions);
    if (previewOptions.view === 'presentation-dependencies' || previewOptions.view === 'presentation-dependency-bundle') {
      return previewPptxDependencies(entries,filePath,previewOptions);
    }
    return projectPptxPresentationAst({ ast: documentAst, entries, filePath, resourceUrlBuilder: previewOptions.resourceUrlBuilder });
  };
  const acceptSaved = () => {
    cleanCursor = cursor;
    savedSigned = digitalSignatureParts.length > 0;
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
      return true;
    },
    redo() {
      if (cursor >= history.length) return false;
      restore(history[cursor].after);
      cursor += 1;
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
      if (!/\.(?:pptx|pptm|potx|potm|ppsx|ppsm)$/iu.test(targetPath)) throw new Error(`Cannot save PPTX session as ${targetPath}`);
      return session.save();
    },
    acceptSaved,
    preview,
    inspectPackage(request, signal) {
      const report = inspectPptxSourceEntries(materializedEntries(), filePath, sourcePhysicalEntries, request, signal);
      if (report.section !== 'signatures') return report;
      const signatureState = digitalSignatureParts.length ? 'present' : !sourceSigned ? 'unsigned'
        : savedSigned ? 'removal-pending' : 'removed';
      return { ...report, signatureState };
    },
    validateSchema(request, signal) {
      return validatePptxSchema(materializedEntries(), request, signal);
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
      const resource = preview({ resourceUrlBuilder: () => '' }).resources[normalized];
      if (!resource) throw new Error(`OOXML preview resource was not found: ${resourceId}`);
      const source = materializedEntries().get(normalized);
      if (!source) throw new Error(`OOXML preview resource was not found: ${resourceId}`);
      const font = isPptxPreviewFontMime(resource.mimeType) ? readPptxEmbeddedFont(source) : undefined;
      return Object.freeze({ bytes: Buffer.from(font?.bytes ?? source), mimeType: resource.mimeType });
    },
    entries: () => materializedEntries(),
    close() {
      sourceEntries = new Map();
      documentAst = undefined;
      history = [];
      cursor = 0;
      cleanCursor = 0;
      digitalSignatureParts = Object.freeze([]);
    },
  };
  return Object.freeze(session);
}

export async function createPptxDocumentSessionWithPassword(filePath, input, options = {}) {
  const { password, maxDecryptedBytes, maxEncryptedBytes, maxSpinCount, cryptography = officeCryptography, ...rest } = options;
  const decrypted = await decryptOfficeOpenXmlPackage(input, {
    password,
    cryptography,
    ...(maxDecryptedBytes === undefined ? {} : { maxDecryptedBytes }),
    ...(maxEncryptedBytes === undefined ? {} : { maxEncryptedBytes }),
    ...(maxSpinCount === undefined ? {} : { maxSpinCount }),
  });
  return createPptxDocumentSession(filePath, decrypted, { ...rest, cryptography, encryptedSource: true });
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
