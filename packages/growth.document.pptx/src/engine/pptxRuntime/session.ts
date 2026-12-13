// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/session.mjs
import { createCipheriv, createDecipheriv, createHash, createHmac, randomBytes, timingSafeEqual } from 'node:crypto';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { nextDocumentGuid } from '@mokrew/document/opc/opc/documentIdentifier';
import { readOfficeFileAttachment } from '@mokrew/document/opc/ooxml/embeddedFile';
import { decryptOfficeOpenXmlPackage, encryptOfficeOpenXmlPackage } from '@mokrew/document/opc/ooxml/encryption';
import { normalizePartPath } from '@mokrew/document/opc/projection/pathUtils';
import { parsePptxDocument } from './parser/document.js';
import { materializePptxPresentationAst, pptxClipboardParts } from './compiler/presentationMaterializer.js';
import { compilePptxArchive } from './compiler/package.js';
import { pptxPreviewResource, projectPptxPresentationAst } from './render/presentationProjection.js';
import { searchPptxPresentation } from './render/searchProjection.js';
import { applyPptxTransaction } from './editor/transaction.js';
import { previewPptxShapeMerge } from './editor/mergeShapes.js';
import { PptxSlideClipboard } from './slideClipboard.js';
import { compilePptxSlideFragment } from './compiler/clipboardSlides.js';
import { maxPptxSlideImportBytes, pptxSlideImportBytes } from './editor/importSlides.js';
import { createPptxModificationGate } from './editor/modifyVerifier.js';
import { inspectPptxTimingAst } from './ast/timingStructure.js';
import { freezePptxSnapshot } from './ast/immutable.js';
import { retainPptxNodeIdentities } from './ast/nodeIdentity.js';
import { readPptxResourceBytes } from './ast/resourceBytes.js';
import { exportPptxPictureSelection } from './render/pictureExport.js';
import { readPptxAgentView, readPptxSelection } from './ast/agentView.js';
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
  input = Buffer.from(input);
  const { ast: initialAst, entries: initialEntries, physicalEntries: sourcePhysicalEntries } = parsePptxDocument(input);
  const assertEditable = createPptxModificationGate(initialAst.modifyVerifier);
  let sourceEntries = initialEntries;
  let documentAst = freezePptxSnapshot(initialAst);
  const slideImportPreviews = new Map();
  const clipboard = options.slideClipboard ?? new PptxSlideClipboard();
  let branchIdentityAst;
  let history = [];
  let cursor = 0;
  let revision = 0;
  let cleanCursor = 0;
  const legacyFallbackCount = 0;
  const liveSignatureParts = () => documentAst.presentation.package.specialParts.signatures;
  let digitalSignatureParts = liveSignatureParts();
  const sourceSigned = digitalSignatureParts.length > 0;
  let savedSigned = sourceSigned;
  let encryptedSource = options.encryptedSource === true;
  const sessionId = 'pptx:' + randomBytes(16).toString('hex');
  const sourceDigest = sha256Hex(input);

  const snapshot = () => Object.freeze({ ast: documentAst, sourceEntries, legacyFallbackCount, revision });
  const restore = (value) => {
    const lineage = retainPptxNodeIdentities(branchIdentityAst ?? documentAst, value.ast);
    branchIdentityAst = lineage === value.ast ? undefined : lineage;
    documentAst = value.ast;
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
  let lastCompilation;
  const serializePackage = (archiveMode = options.archiveMode ?? 'full') => {
    if (archiveMode !== 'full' && archiveMode !== 'incremental') throw new TypeError('Unknown PPTX archive compilation mode');
    if (documentAst === initialAst && sourceEntries === initialEntries) {
      lastCompilation = Object.freeze({ revision, archiveMode: 'original', reusedCount: initialEntries.size, regeneratedCount: 0, changedParts: Object.freeze([]) });
      return Buffer.from(input);
    }
    const compiled = compilePptxArchive(documentAst, sourceEntries, initialEntries,
      archiveMode === 'incremental' ? { incrementalFrom: input } : {});
    lastCompilation = Object.freeze({ revision, archiveMode: compiled.archiveMode, changedParts: compiled.changedParts,
      reusedCount: compiled.reusedParts.length, regeneratedCount: compiled.regeneratedCount,
      ...(archiveMode === 'incremental' && compiled.archiveMode === 'full' ? { fallback: 'no-reusable-entries' } : {}) });
    return compiled.bytes;
  };
  const receipts = new Map();
  const mutate = (command, { derived = false, dryRun = false, baseRevision, parentTransactionId, requestId, signal } = {}) => {
    if (!documentAst) throw new Error('PPTX session is closed');
    assertEditable();
    const parent = history[cursor - 1];
    if (derived && (!parent || baseRevision === undefined || parentTransactionId !== parent.transactionId)) {
      throw new Error('PPTX derived edit requires the current parent transaction and base revision');
    }
    let fingerprint;
    if (requestId !== undefined) {
      if (derived || typeof requestId !== 'string' || !requestId.trim() || requestId.length > 128 || !Number.isSafeInteger(baseRevision)) {
        throw new TypeError('PPTX retry requires a request ID and base revision');
      }
      fingerprint = createHash('sha256').update(JSON.stringify([baseRevision, command])).digest('hex');
      const prior = receipts.get(requestId);
      if (prior) {
        if (prior.fingerprint !== fingerprint) throw new Error('PPTX request ID already used for another edit');
        return prior.receipt;
      }
    }
    const remember = receipt => {
      if (requestId !== undefined) {
        if (receipts.size >= 128) receipts.delete(receipts.keys().next().value);
        receipts.set(requestId, { fingerprint, receipt });
      }
      return receipt;
    };
    signal?.throwIfAborted();
    const before = snapshot();
    const historyBefore = history;
    const cleanBefore = cleanCursor;
    // A discarded undo branch reserves its IDs for the next real edit without dirtying a clean snapshot.
    const branch = branchIdentityAst?.retiredIdentities;
    const working = branchIdentityAst ? { ...before, ast: branchIdentityAst } : before;
    const candidate = applyPptxTransaction(working, command, { ...options, signal, derived, dryRun }, baseRevision);
    signal?.throwIfAborted();
    const { result } = candidate;
    // Validation and edit planning must exactly match a commit. Stop before
    // publishing anything, including branch identity and retry bookkeeping.
    if (dryRun) return result;
    if (!result.changed) {
      return remember(Object.freeze({ ...result, revision, ...(derived ? { rollback: () => undefined } : {}) }));
    }
    // The service truncates redo commands when a branch is replaced. Replay
    // must still reserve identities that only those discarded commands issued.
    const replayCommand = branch && !derived ? freezePptxSnapshot({
      kind: 'pptx.internal.branch', retiredIdentities: branch, command: structuredClone(command),
    }) : undefined;
    documentAst = candidate.ast;
    branchIdentityAst = undefined;
    revision += 1;
    digitalSignatureParts = liveSignatureParts();
    if (!derived) {
      if (cleanCursor > cursor) cleanCursor = -1;
      history = history.slice(0, cursor);
      const transactionId = sessionId + '/' + revision;
      history.push(Object.freeze({ before, after: snapshot(), transactionId }));
      cursor += 1;
      return remember(Object.freeze({ ...result, revision, transactionId, ...(replayCommand ? { replayCommand } : {}) }));
    }
    if (cleanCursor >= cursor) cleanCursor = -1;
    history = history.slice(0, cursor);
    history[cursor - 1] = Object.freeze({ ...parent, after: snapshot() });
    const appliedRevision = revision;
    let active = true;
    return Object.freeze({
      ...result,
      revision,
      parentTransactionId,
      rollback() {
        if (!active) return;
        if (revision !== appliedRevision) throw new Error('PPTX derived rollback revision is stale');
        active = false;
        restore(before);
        history = historyBefore;
        cleanCursor = cleanCursor === cursor ? -1 : cleanBefore;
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
    if (previewOptions.view === 'selection-reference') {
      return Object.freeze({ revision, text: readPptxSelection(documentAst, previewOptions.anchor) });
    }
    if (previewOptions.view === 'pptx-agent-ast' || previewOptions.view === 'pptx-agent-resource') {
      const snapshot = previewOptions.savedSource && revision === 0 ? 'source@' + sourceDigest : sessionId + '@' + revision;
      const expected = previewOptions.selector?.snapshot;
      if (previewOptions.selector?.offset > 0 && !expected) {
        throw new Error('PPTX 分页续读必须携带首次读取的快照 snapshot。');
      }
      if (expected !== undefined && expected !== snapshot) throw new Error('PPTX 快照版本已变更，请从第一页重新读取。');
      if (previewOptions.view === 'pptx-agent-resource') {
        const path = previewOptions.resource;
        const descriptor = typeof path === 'string' && pptxPreviewResource(documentAst, path);
        if (!descriptor || !descriptor.mimeType.startsWith('image/')) throw new Error('当前快照中找不到该图像资源。');
        return Object.freeze({ snapshot, revision, ...session.readPreviewResource(path) });
      }
      return Object.freeze({
        snapshot,
        ...readPptxAgentView(documentAst, previewOptions.selector, previewOptions.page),
        revision,
      });
    }
    if (previewOptions.view === 'presentation-timing-structure') {
      const slide = documentAst.presentation.slides.find(({ id }) => id === previewOptions.slideId);
      if (!slide) throw new Error('PPTX slide was not found: ' + previewOptions.slideId);
      return { ...inspectPptxTimingAst(slide, previewOptions), revision };
    }
    if (previewOptions.view === 'shape-clipboard') {
      const parts = documentAst === initialAst ? sourceEntries : pptxClipboardParts(documentAst, sourceEntries, [previewOptions.slideId]);
      return capturePptxShapes(parts, documentAst, previewOptions);
    }
    if (previewOptions.view === 'slide-clipboard') {
      const { token, slideIds, sameDocument } = previewOptions;
      if (!documentAst) throw new Error('PPTX session is closed');
      if (token !== undefined) return clipboard.read(token, sessionId, sameDocument === true);
      const available = new Set(documentAst.presentation.slides.map(slide => slide.id));
      if (!Array.isArray(slideIds) || !slideIds.length || new Set(slideIds).size !== slideIds.length
          || !slideIds.every(id => available.has(id))) throw new TypeError('请选择有效的幻灯片。');
      const ids = [...slideIds];
      const ast = documentAst;
      const entries = sourceEntries;
      const key = clipboard.capture(sessionId, local => {
        if (local && ast === documentAst) return { duplicateIds: ids, revision };
        // Only the fragment, never the original package, can leave the session.
        const parts = ast === initialAst ? entries : pptxClipboardParts(ast, entries, ids);
        const bytes = compilePptxSlideFragment(parts, ids);
        if (bytes.byteLength > maxPptxSlideImportBytes) throw new RangeError('所选幻灯片及其资源超过 20 MiB，请减少复制页数。');
        return { slideNumbers: ids.map((_, index) => index + 1), dataBase64: Buffer.from(bytes).toString('base64') };
      });
      return { token: key, count: ids.length };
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
  const acceptSaved = (expectedRevision = revision) => {
    if (!documentAst) throw new Error('PPTX session is closed');
    if (revision !== expectedRevision) throw new Error('PPTX saved revision is stale');
    cleanCursor = cursor;
    savedSigned = digitalSignatureParts.length > 0;
  };

  const session = {
    state,
    lastCompilation: () => lastCompilation,
    assertEditable,
    ast: () => documentAst,
    preflight: (command, { baseRevision = revision, signal } = {}) => mutate(command, { dryRun: true, baseRevision, signal }),
    apply: (command, { baseRevision, requestId, signal } = {}) => mutate(command, { baseRevision, requestId, signal }),
    replay(record) {
      if (record.kind !== 'pptx.internal.branch') return mutate(record);
      const { retiredIdentities, command } = record;
      const previous = branchIdentityAst;
      branchIdentityAst = retainPptxNodeIdentities({ ...documentAst, retiredIdentities }, documentAst);
      try { return mutate(command, { baseRevision: revision }); }
      catch (error) { branchIdentityAst = previous; throw error; }
    },
    applyDerived: (command, { baseRevision, parentTransactionId, signal } = {}) =>
      mutate(command, { derived: true, baseRevision, parentTransactionId, signal }),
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
    entries: () => new Map([...materializedEntries()].map(([path, bytes]) => [path, Buffer.from(bytes)])),
    close() {
      receipts.clear();
      slideImportPreviews.clear();
      clipboard.detach(sessionId, !!options.slideClipboard);
      lastCompilation = undefined;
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
