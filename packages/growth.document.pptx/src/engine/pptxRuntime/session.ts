// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/session.mjs
import { createCipheriv, createDecipheriv, createHash, createHmac, randomBytes, timingSafeEqual } from 'node:crypto';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { nextDocumentGuid } from '@mokrew/document/opc/opc/documentIdentifier';
import { readOfficeFileAttachment } from '@mokrew/document/opc/ooxml/embeddedFile';
import { discoverOoxmlDigitalSignatureParts } from '@mokrew/document/opc/ooxml/packageModel';
import { decryptOfficeOpenXmlPackage, encryptOfficeOpenXmlPackage } from '@mokrew/document/opc/ooxml/encryption';
import { normalizePartPath } from '@mokrew/document/opc/projection/pathUtils';
import { parsePptxDocument } from './parser/document.js';
import { materializePptxPresentationAst } from './compiler/presentationMaterializer.js';
import { compilePptxArchive } from './compiler/package.js';
import { pptxPreviewResource, projectPptxPresentationAst } from './render/presentationProjection.js';
import { searchPptxPresentation } from './render/searchProjection.js';
import { applyPptxTransaction } from './editor/transaction.js';
import { previewPptxShapeMerge } from './editor/mergeShapes.js';
import { maxPptxSlideImportBytes, pptxSlideImportBytes } from './editor/importSlides.js';
import { createPptxModificationGate } from './editor/modifyVerifier.js';
import { inspectPptxTimingAst } from './ast/timingStructure.js';
import { retainPptxNodeIdentities } from './ast/nodeIdentity.js';
import { readPptxResourceBytes } from './ast/resourceBytes.js';
import { exportPptxPictureSelection } from './render/pictureExport.js';
import { readPptxAgentView } from './ast/agentView.js';
import { capturePptxShapes } from './editor/shapeClipboard.js';
import { previewPptxSvgPaint } from './editor/iconPaint.js';
import { isPptxPreviewFontMime, readPptxEmbeddedFont } from './presentation/embeddedFonts.js';
import { previewPptxDependencies } from './presentation/dependencyBundle.js';
import { inspectPptxSourceEntries, validatePptxSchema } from './presentation/packageInspection.js';

const officeCryptography = { createCipheriv, createDecipheriv, createHash, createHmac, timingSafeEqual };
const officeEntropy = { bytes: randomBytes };

function embeddedSlideObject(shapes, id) {
  for (const shape of shapes ?? []) {
    if (shape.id === id && shape.type === 'embedded-object') return shape.embeddedObject;
    const nested = shape.children && embeddedSlideObject(shape.children, id);
    if (nested) return nested;
  }
}

export function createPptxDocumentSession(filePath, input, options = {}) {
  if (!/\.(?:pptx|pptm|potx|potm|ppsx|ppsm)$/iu.test(filePath)) throw new Error('PPTX document session requires a PowerPoint OOXML file');
  const { ast: initialAst, entries: initialEntries, physicalEntries: sourcePhysicalEntries } = parsePptxDocument(input);
  const assertEditable = createPptxModificationGate(initialAst.modifyVerifier);
  let sourceEntries = initialEntries;
  let documentAst = initialAst;
  const slideImportPreviews = new Map();
  let branchIdentityAst;
  let history = [];
  let cursor = 0;
  let revision = 0;
  let cleanCursor = 0;
  let legacyFallbackCount = 0;
  let digitalSignatureParts = discoverOoxmlDigitalSignatureParts(sourceEntries);
  const sourceSigned = digitalSignatureParts.length > 0;
  const liveSignatureParts = () => documentAst.signatureRemoval ? Object.freeze([]) : discoverOoxmlDigitalSignatureParts(sourceEntries);
  let savedSigned = sourceSigned;
  let encryptedSource = options.encryptedSource === true;
  const sessionId = `pptx:${nextDocumentGuid()}`;
  const sourceDigest = sha256Hex(input);

  const snapshot = () => Object.freeze({ ast: documentAst, sourceEntries, legacyFallbackCount, revision });
  const restore = (value) => {
    const lineage = retainPptxNodeIdentities(branchIdentityAst ?? documentAst, value.ast);
    branchIdentityAst = lineage === value.ast ? undefined : lineage;
    documentAst = value.ast;
    sourceEntries = value.sourceEntries;
    legacyFallbackCount = value.legacyFallbackCount;
    digitalSignatureParts = liveSignatureParts();
  };
  const state = () => Object.freeze({
    id: sessionId,
    filePath,
    format: 'pptx',
    sourceHash: sourceDigest,
    revision,
    dirty: cursor !== cleanCursor,
    canUndo: cursor > 0,
    canRedo: cursor < history.length,
    nativeAst: true,
    legacyFallbackCount,
  });
  const materializedEntries = () => materializePptxPresentationAst(documentAst, sourceEntries);
  const serializePackage = (archiveMode = 'full') => {
    if (archiveMode !== 'full' && archiveMode !== 'incremental') throw new TypeError('Unknown PPTX archive compilation mode');
    if (documentAst === initialAst && sourceEntries === initialEntries) return Buffer.from(input);
    return compilePptxArchive(documentAst, sourceEntries, initialEntries,
      archiveMode === 'incremental' ? { incrementalFrom: input } : {}).bytes;
  };
  const mutate = (command, { derived = false, baseRevision } = {}) => {
    assertEditable();
    const before = snapshot();
    const historyBefore = derived ? [...history] : undefined;
    // A discarded undo branch reserves its IDs for the next real edit without dirtying a clean snapshot.
    const working = branchIdentityAst ? { ...before, ast: branchIdentityAst } : before;
    const candidate = applyPptxTransaction(working, command, options, baseRevision);
    const { result } = candidate;
    if (!result.changed) {
      return Object.freeze({ ...result, revision, ...(derived ? { rollback: () => undefined } : {}) });
    }
    documentAst = candidate.ast;
    branchIdentityAst = undefined;
    sourceEntries = candidate.sourceEntries;
    legacyFallbackCount = candidate.legacyFallbackCount;
    revision += 1;
    digitalSignatureParts = liveSignatureParts();
    if (!derived) {
      if (cleanCursor > cursor) cleanCursor = -1;
      history = history.slice(0, cursor);
      history.push(Object.freeze({ before, after: snapshot(), command, result }));
      cursor += 1;
      return Object.freeze({ ...result, revision });
    }
    let active = true;
    return Object.freeze({
      ...result,
      revision,
      rollback() {
        if (!active) return;
        active = false;
        restore(before);
        history = historyBefore;
        revision += 1;
      },
    });
  };
  const preview = (previewOptions = {}) => {
    if (previewOptions.view === 'presentation-revision') return Object.freeze({ revision });
    if (previewOptions.view === 'presentation-shape-merge') {
      return { ...previewPptxShapeMerge(documentAst, previewOptions), revision };
    }
    if (previewOptions.view === 'presentation-import-source') {
      const { sourceToken, resource, release } = previewOptions;
      if (release === true) {
        slideImportPreviews.delete(sourceToken);
        return {};
      }
      if (typeof sourceToken === 'string') {
        const source = slideImportPreviews.get(sourceToken);
        if (!source) throw new Error('The PPTX import preview has expired.');
        const descriptor = pptxPreviewResource(source.ast, resource);
        const bytes = descriptor && readPptxResourceBytes(source.ast, source.entries, resource);
        if (!descriptor || !bytes) throw new Error('The PPTX import preview resource is unavailable.');
        return { mime: descriptor.mimeType, base64: Buffer.from(bytes).toString('base64') };
      }
      const input = pptxSlideImportBytes(previewOptions.dataBase64);
      const { ast, entries } = parsePptxDocument(input);
      const { presentation } = projectPptxPresentationAst({ ast, filePath: 'source.pptx' });
      const token = nextDocumentGuid();
      slideImportPreviews.set(token, { ast, entries });
      if (slideImportPreviews.size > 3) slideImportPreviews.delete(slideImportPreviews.keys().next().value);
      return { sourceToken: token, presentation };
    }
    if (previewOptions.view === 'search') {
      const query = typeof previewOptions.query === 'string' ? previewOptions.query.trim() : '';
      const page = typeof previewOptions.page === 'number' ? previewOptions.page : undefined;
      return { kind: 'pptx.search-projection', revision, matches: searchPptxPresentation(documentAst.presentation, query, page) };
    }
    if (previewOptions.view === 'pptx-agent-ast') {
      return Object.freeze({
        ...readPptxAgentView(documentAst, previewOptions.selector, previewOptions.page),
        revision,
      });
    }
    if (previewOptions.view === 'presentation-timing-structure') {
      const slide = documentAst.presentation.slides.find(({ id }) => id === previewOptions.slideId);
      if (!slide) throw new Error('PPTX slide was not found: ' + previewOptions.slideId);
      return { ...inspectPptxTimingAst(slide, previewOptions), revision };
    }
    if (previewOptions.view === 'shape-clipboard') return capturePptxShapes(materializedEntries(), documentAst, previewOptions);
    if (previewOptions.view === 'slide-clipboard') {
      const requested = previewOptions.slideIds;
      if (!Array.isArray(requested) || !requested.length || new Set(requested).size !== requested.length) {
        throw new TypeError('Choose slides to copy');
      }
      const pages = documentAst.presentation.slides;
      const slideNumbers = requested.map(id => pages.findIndex(slide => slide.id === id) + 1);
      if (slideNumbers.some(page => !page)) throw new Error('One or more copied slides no longer exist');
      const bytes = serializePackage();
      return { slideNumbers, ...(bytes.byteLength <= maxPptxSlideImportBytes ? { dataBase64: bytes.toString('base64') } : {}) };
    }
    if (previewOptions.view === 'svg-paint') return previewPptxSvgPaint(documentAst, sourceEntries, previewOptions);
    if (previewOptions.view === 'presentation-export-pictures') {
      return { ...exportPptxPictureSelection(documentAst, sourceEntries, previewOptions), revision };
    }
    if (previewOptions.view === 'presentation-attachment') {
      const slide = documentAst.presentation.slides.find(({ id }) => id === previewOptions.slideId);
      const embedded = embeddedSlideObject(slide?.directElements ?? slide?.elements, previewOptions.shapeId);
      const part = embedded?.kind === 'embedded' && embedded.sourcePartPath;
      const bytes = part && readPptxResourceBytes(documentAst, sourceEntries, part);
      if (!bytes) throw new Error('The selected embedded attachment is unavailable.');
      const file = embedded.programId === 'Package' ? readOfficeFileAttachment(bytes) : undefined;
      return { name: file?.name ?? part.split('/').at(-1), base64: Buffer.from(file?.bytes ?? bytes).toString('base64') };
    }
    if (previewOptions.view === 'presentation-dependencies' || previewOptions.view === 'presentation-dependency-bundle') {
      return previewPptxDependencies(materializedEntries(),filePath,previewOptions);
    }
    return projectPptxPresentationAst({ ast: documentAst, filePath, revision, resourceUrlBuilder: previewOptions.resourceUrlBuilder });
  };
  const acceptSaved = () => {
    cleanCursor = cursor;
    savedSigned = digitalSignatureParts.length > 0;
  };

  const session = {
    state,
    assertEditable,
    ast: () => documentAst,
    apply: (command, { baseRevision } = {}) => mutate(command, { baseRevision }),
    applyDerived: (command) => mutate(command, { derived: true }),
    undo() {
      if (cursor === 0) return false;
      assertEditable();
      restore(history[cursor - 1].before);
      cursor -= 1;
      revision += 1;
      return true;
    },
    redo() {
      if (cursor >= history.length) return false;
      assertEditable();
      restore(history[cursor].after);
      cursor += 1;
      revision += 1;
      return true;
    },
    serialize({ archiveMode } = {}) {
      if (encryptedSource) throw new Error('This session came from an encrypted source; use serializeEncrypted to avoid exposing plaintext');
      return serializePackage(archiveMode);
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
      const resource = pptxPreviewResource(documentAst, normalized);
      if (!resource) throw new Error(`OOXML preview resource was not found: ${resourceId}`);
      const source = readPptxResourceBytes(documentAst, sourceEntries, normalized);
      if (!source) throw new Error(`OOXML preview resource was not found: ${resourceId}`);
      const font = isPptxPreviewFontMime(resource.mimeType) ? readPptxEmbeddedFont(source) : undefined;
      return Object.freeze({ bytes: Buffer.from(font?.bytes ?? source), mimeType: resource.mimeType });
    },
    entries: () => materializedEntries(),
    close() {
      slideImportPreviews.clear();
      sourceEntries = new Map();
      documentAst = undefined;
      branchIdentityAst = undefined;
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
