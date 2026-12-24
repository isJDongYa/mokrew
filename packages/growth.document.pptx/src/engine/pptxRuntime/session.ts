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
import { omitUndefined, optionalField, isObject as fields, isList as list, strings } from '@mokrew/contracts/field-values';
import type { DocumentFields } from '@mokrew/contracts/document-engine';
import type { NativeSession, ReviewContext } from '@mokrew/document/native';
import type { OoxmlReadLimits } from '@mokrew/document/opc/opc/package';
import type { OoxmlXmlElement, OoxmlPackageRelationship } from '@mokrew/document/opc/ooxml/index';
import type { SlideRules } from './compatibility/profiles.js';
import type { Draft, TransactionSnapshot, ClipboardEntry } from './editor/transaction.js';
import type { ComparisonOptions, Version } from './ast/comparison.js';
import type { PresentationDrawing, PresentationEdit, PresentationSnapshot } from './presentationTypes.js';
import { createCipheriv, createDecipheriv, createHash, createHmac, randomBytes, timingSafeEqual } from 'node:crypto';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { nextDocumentGuid } from '@mokrew/document/opc/opc/documentIdentifier';
import { readOfficeFileAttachment } from '@mokrew/document/opc/ooxml/embeddedFile';
import { decryptOfficeOpenXmlPackage, encryptOfficeOpenXmlPackage } from '@mokrew/document/opc/ooxml/encryption';
import { reviewPresentation } from './compatibility/review.js';
import { pptxPreflightKey } from './editor/preflightIdentity.js';
import { normalizePartPath } from '@mokrew/document/opc/projection/pathUtils';
import { pptxCopyIdentity } from './ast/packageIdentity.js';
import { openPptxDocument, parsePptxDocument } from './parser/document.js';
import { materializePptxPresentationAst, pptxClipboardParts } from './compiler/presentationMaterializer.js';
import { assemblePresentation, picturePresentation, selectPresentationPages } from './presentationAssembly.js';
import { compressPresentation } from './editor/compressPresentation.js';
import { planDeliveryCopy, prepareDeliveryCopy } from './editor/deliveryCopy.js';
import { compilePptxArchive } from './compiler/package.js';
import { pptxPreviewResource, projectPptxPresentationAst } from './render/presentationProjection.js';
import { inspectPptxChangeTargets } from './ast/changeTargets.js';
import { agentPageReview } from './ast/agentPageReview.js';
import { projectPptxDeliveryFormat } from './ast/deliveryFormat.js';
import { deliveryReport } from './render/delivery.js';
import { createPptxExportQueue } from './render/exportQueue.js';
import { localSlideRules, slideRenderOptions } from './compatibility/profiles.js';
import { createPptxPageCache } from './render/pageCache.js';
import { resetPptxFontIndex } from './render/localFonts.js';
import { createFrameProjection } from './render/authorFrames.js';
import { candidateTextFit, compareLayout, inspectPage, measurePageText } from './render/pageInspection.js';
import { searchPptxPresentation } from './render/searchProjection.js';
import { editPlan } from './editor/editPlan.js';
import { drawingRevisionJournal } from './ast/drawingRevision.js';
import { tableTrackJournal } from './ast/tableIdentity.js';
import { editPptxAstThemeDesign } from './editor/themeDesign.js';
import { applyPptxTransaction } from './editor/transaction.js';
import { previewPptxShapeMerge } from './editor/mergeShapes.js';
import { PptxDrawingClipboard } from './drawingClipboard.js';
import { PptxSlideClipboard } from './slideClipboard.js';
import { compilePptxSlideFragment, selectedPptxSlideParts } from './compiler/clipboardSlides.js';
import { pptxLayoutMatches } from './ast/layoutMatch.js';
import { maxPptxSlideImportBytes, pptxSlideImportBytes } from './editor/importSlides.js';
import { createPptxModificationGate } from './editor/modifyVerifier.js';
import { inspectPptxTimingAst } from './ast/timingStructure.js';
import { compareVersions } from './ast/comparison.js';
import { comparePptxQuality } from './ast/quality.js';
import { freezePptxSnapshot } from './ast/immutable.js';
import { retainPptxNodeIdentities } from './ast/nodeIdentity.js';
import { compileWorkbook } from './compiler/embeddedWorkbook.js';
import { readPptxResourceBytes } from './ast/resourceBytes.js';
import { exportPptxPictureSelection } from './render/pictureExport.js';
import { pptxPagePixels } from './render/pageRaster.js';
import { defaultPptxAgentScope, readPptxAgentView, readPptxSelection, selectSlideByIdOrPage } from './ast/agentView.js';
import { capturePptxShapes } from './editor/shapeClipboard.js';
import { previewPptxSvgPaint } from './editor/iconPaint.js';
import { isPptxPreviewFontMime, readPptxEmbeddedFont } from './presentation/embeddedFonts.js';
import { previewPptxDependencies, previewPresentationHandoff } from './presentation/dependencyBundle.js';
import { inspectPptxSourceEntries, validatePptxSchema } from './presentation/packageInspection.js';

// Snapshot access is limited to other sessions opened by this driver. Raw
// nodes and source buffers never travel in a public projection request.
type ParsedDocument = ReturnType<typeof parsePptxDocument>;
type EncryptionOptions = NonNullable<Parameters<typeof encryptOfficeOpenXmlPackage>[1]>;
type SessionOptions = Pick<EncryptionOptions, 'cryptography' | 'entropy'> & {
  signal?: AbortSignal;
  readLimits?: OoxmlReadLimits;
  agentAccess?: { comments?: boolean; hiddenSlides?: boolean; notes?: boolean };
  drawingClipboard?: PptxDrawingClipboard;
  slideClipboard?: PptxSlideClipboard;
  encryptedSource?: boolean;
  pageCacheBytes?: number;
  rules?: SlideRules;
  archiveMode?: 'full' | 'incremental';
};
type LiveDocument = {
  input: Uint8Array;
  initialAst: PresentationSnapshot;
  initialEntries: ParsedDocument['entries'];
  physicalEntries: ParsedDocument['physicalEntries'];
  documentAst: PresentationSnapshot;
  savedAst: PresentationSnapshot;
};
type Compilation = { revision: number; archiveMode: string; changedParts: readonly string[];
  reusedCount: number; regeneratedCount: number; fallback?: string };
type Transaction = ReturnType<typeof applyPptxTransaction>;
type Operation = Parameters<typeof projectPptxDeliveryFormat>[2][number];
type HistoryItem = { before: TransactionSnapshot; after: TransactionSnapshot; transactionId: string; operations: Operation[] };
type ReplayData = { kind: string; command: PresentationEdit; retiredIdentities?: PresentationSnapshot['retiredIdentities'];
  snapshots?: [string, ClipboardEntry][]; trackIds?: readonly number[]; modificationIds?: readonly number[] };
type Receipt = Transaction['result'] & { revision: number; transactionId?: string; replayCommand?: ReplayData; rollback?: () => void };
type MutationOptions = {
  derived?: boolean; dryRun?: boolean; recovering?: boolean; checkQuality?: boolean;
  baseRevision?: number; parentTransactionId?: string; requestId?: string; signal?: AbortSignal;
  replayClipboard?: ReadonlyMap<string, ClipboardEntry>;
  replayTrackIds?: readonly number[]; replayModificationIds?: readonly number[];
};
type Preflight = { key: string; revision: number; savedRevision: number; result: Transaction['result']; plan?: Transaction };
type ImportPreview = Pick<Version,'ast'|'entries'>;
type PreviewOptions = DocumentFields & {
  signal?: AbortSignal;
  resourceUrlBuilder?: (file: string, part: string) => string;
  publish?: (...args: [Uint8Array | ReturnType<typeof selectPresentationPages>]
      | Parameters<NonNullable<Parameters<typeof previewPresentationHandoff>[2]>>) => void;
};
type CachedPage = ReturnType<ReturnType<typeof createPptxPageCache>['render']>;
type ComparisonSource = Version & { restricted?: boolean; revision?: number; canCompare?: boolean };
const comparisonSources = new WeakMap<object, (savedSource: boolean) => ComparisonSource>();
const officeCryptography = { createCipheriv, createDecipheriv, createHash, createHmac, timingSafeEqual };
const officeEntropy = { bytes: randomBytes };

function integers(value: unknown): value is number[] {
  return list(value) && value.every(item => Number.isSafeInteger(item));
}
function optionalString(value: unknown) {
  if (value === undefined || typeof value === 'string') return value;
  throw new TypeError('Expected a string in PPTX request');
}
function optionalNumber(value: unknown) {
  if (value === undefined || typeof value === 'number' && Number.isFinite(value)) return value;
  throw new TypeError('Expected a finite number in PPTX request');
}

// Stored undo records cross a serialization boundary. Reject malformed history
// before it can change the live identity set or supply a native drawing tree.
function xmlName(value: unknown) {
  return fields(value) && typeof value.qualifiedName === 'string' && typeof value.prefix === 'string'
    && typeof value.localName === 'string' && typeof value.namespaceUri === 'string';
}
function drawingSource(value: unknown): value is OoxmlXmlElement {
  if (!fields(value) || value.kind !== 'element') return false;
  const nodes = [value];
  const visited = new Set<object>();
  for (const node of nodes) {
    if (visited.has(node) || !xmlName(node.name) || !list(node.attributes) || !list(node.children)
      || !node.attributes.every(a => fields(a) && xmlName(a.name) && typeof a.value === 'string')) return false;
    visited.add(node);
    for (const child of node.children) {
      if (!fields(child)) return false;
      if (child.kind === 'element') nodes.push(child);
      else if (typeof child.value !== 'string' || !(child.kind === 'text' || child.kind === 'cdata'
        || child.kind === 'comment' || child.kind === 'doctype'
        || child.kind === 'processing-instruction' && typeof child.target === 'string')) return false;
    }
  }
  return true;
}
function relationships(value: unknown): value is OoxmlPackageRelationship[] {
  return list(value) && value.every(r => fields(r) && typeof r.id === 'string' && typeof r.type === 'string'
    && typeof r.target === 'string' && (r.targetMode === 'Internal' || r.targetMode === 'External')
    && typeof r.resolvedTarget === 'string' && (r.diagnostic === undefined || typeof r.diagnostic === 'string'));
}
function clipboardEntry(value: unknown): value is ClipboardEntry {
  if (!fields(value) || !fields(value.fragment) || typeof value.sameDocument !== 'boolean') return false;
  const { fragment, kind } = value;
  if (kind === 'presentation.importSlides') {
    return list(fragment.parts) && fragment.parts.every(item => strings(item) && item.length === 2);
  }
  if (kind !== 'presentation.pasteShapes' && kind !== 'presentation.paintShapeFormat' && kind !== 'presentation.paintShapeAnimation') return false;
  const { manifest, assets } = fragment;
  return fields(manifest) && manifest.version === 1 && typeof manifest.conformance === 'string' &&
    typeof manifest.slidePart === 'string' && drawingSource(fragment.source) && relationships(fragment.relationships)
    && list(assets) && assets.every(a => fields(a) && typeof a.part === 'string' && typeof a.mimeType === 'string'
      && typeof a.dataBase64 === 'string' && relationships(a.relationships));
}
function readClipboard(value: unknown) {
  if (!list(value)) throw new TypeError('Invalid PPTX clipboard history');
  const entries = new Map<string, ClipboardEntry>();
  for (const pair of value) {
    if (!list(pair) || pair.length !== 2 || typeof pair[0] !== 'string' || entries.has(pair[0]) || !clipboardEntry(pair[1])) {
      throw new TypeError('Invalid PPTX clipboard snapshot');
    }
    entries.set(pair[0], pair[1]);
  }
  return entries;
}
function retiredNodes(value: unknown): value is PresentationSnapshot['retiredIdentities'] {
  return fields(value) && strings(value.slides) && fields(value.shapes) && Object.values(value.shapes).every(strings);
}
function selectedDependencies(value: unknown): value is NonNullable<Parameters<typeof previewPptxDependencies>[3]['selected']> {
  return list(value) && value.every(item => fields(item) && typeof item.id === 'string'
    && typeof item.digest === 'string' && item.permission === true
    && (item.licenseNotice === undefined || typeof item.licenseNotice === 'string'));
}
function picturePositions(value: unknown): value is readonly { slideId: string; shapeId: string }[] {
  return list(value) && value.every(item => fields(item) && typeof item.slideId === 'string' && typeof item.shapeId === 'string');
}
function pageGroups(value: unknown): value is Parameters<typeof assemblePresentation>[0] {
  return list(value) && value.every(g => fields(g) && typeof g.dataBase64 === 'string' && Number.isSafeInteger(g.count)
    && list(g.sections) && g.sections.every(s => fields(s) && typeof s.name === 'string' && integers(s.indexes)));
}
function compressionSettings(value: unknown): value is Parameters<typeof compressPresentation>[1] {
  return fields(value) && (value.mode === 'custom' || value.mode === 'quality' || value.mode === 'target')
    && typeof value.ppi === 'number' && typeof value.quality === 'number'
    && (value.target === undefined || typeof value.target === 'number')
    && [value.hiddenShapes, value.unusedMasters, value.discardImageEditData].every(v => v === undefined || typeof v === 'boolean');
}
function readSelector(value: unknown): DocumentFields & ComparisonOptions {
  if (value === undefined) return {};
  if (!fields(value)) throw new TypeError('PPTX 选择器无效。');
  optionalString(value.slideId);
  optionalString(value.shapeId);
  optionalString(value.snapshot);
  optionalString(value.baselineSnapshot);
  optionalNumber(value.page);
  optionalNumber(value.offset);
  optionalNumber(value.limit);
  if (value.ignoreStyles !== undefined && typeof value.ignoreStyles !== 'boolean') throw new TypeError('PPTX 选择器无效。');
  return value;
}

// The transaction validates each edit-specific payload. Preview and recovery also
// need a valid command envelope before inspecting any of its identifiers.
function readCommand(value: unknown): PresentationEdit {
  if (!fields(value) || typeof value.kind !== 'string') throw new TypeError('A PPTX edit must be a command object');
  optionalString(value.slideId);
  optionalString(value.shapeId);
  if (value.shapeIds !== undefined && !strings(value.shapeIds)) throw new TypeError('Invalid PPTX shape IDs');
  return { ...value, kind: value.kind };
}

function removeOldest<T>(records: Map<string, T>) {
  const first = records.keys().next();
  if (!first.done) records.delete(first.value);
}

function embeddedSlideObject(shapes: readonly PresentationDrawing[] | undefined, id: string): PresentationDrawing['embeddedObject'] {
  for (const shape of shapes ?? []) {
    if (shape.id === id && shape.type === 'embedded-object') return shape.embeddedObject;
    const nested = shape.children && embeddedSlideObject(shape.children, id);
    if (nested) return nested;
  }
  return undefined;
}

function sessionInput(filePath: string, input: Uint8Array, signal?: AbortSignal) {
  signal?.throwIfAborted();
  if (!/\.(?:pptx|pptm|potx|potm|ppsx|ppsm)$/iu.test(filePath)) throw new Error('PPTX document session requires a PowerPoint OOXML file');
  return Buffer.from(input);
}

export function createPptxDocumentSession(filePath: string, input: Uint8Array, { signal, ...options }: SessionOptions = {}) {
  const bytes = sessionInput(filePath, input, signal);
  return attachSession(filePath, bytes, options, parsePptxDocument(bytes, omitUndefined({ limits: options.readLimits, signal })));
}

export async function openPptxDocumentSession(filePath: string, input: Uint8Array, { signal, ...options }: SessionOptions = {}) {
  if (!signal) return createPptxDocumentSession(filePath, input, options);
  const bytes = sessionInput(filePath, input, signal);
  const parsed = await openPptxDocument(bytes, { ...optionalField('limits', options.readLimits), signal });
  signal.throwIfAborted();
  return attachSession(filePath, bytes, options, parsed);
}

function attachSession(filePath: string, input: Uint8Array, options: SessionOptions, parsed: ParsedDocument) {
  const documentAst = freezePptxSnapshot(parsed.ast);
  return createSession(filePath, options, { input, initialAst: parsed.ast, documentAst, savedAst: documentAst,
    initialEntries: parsed.entries, physicalEntries: parsed.physicalEntries });
}

function createSession(filePath: string, options: SessionOptions, active: LiveDocument | undefined) {
  // Drop the original package and all retained roots together on close. An in-flight
  // operation may still own a particular immutable snapshot until it finishes.
  const currentDocument = () => {
    if (!active) throw new Error('PPTX session is closed');
    return active;
  };
  // A host may withhold review text. A selector is supplied by the reader
  // and must never be able to raise the host's access level.
  const readComments = options.agentAccess?.comments !== false;
  const readHidden = options.agentAccess?.hiddenSlides !== false;
  const readNotes = options.agentAccess?.notes !== false;
  const restricted = !readComments || !readHidden || !readNotes;
  function checkAgentScope(ast: PresentationSnapshot, request: DocumentFields) {
    if (readNotes && readHidden) return;
    const selector=readSelector(request.selector);
    const scope=request.view==='pptx-agent-page' ? 'page' : selector.scope ?? defaultPptxAgentScope(selector,request.page);
    const deny=()=>{ throw new Error('当前授权范围不包含所选内容或其派生结果。') };
    if(request.view==='pptx-agent-resource' || typeof scope !== 'string' || !['page','layout','region','slide','shape','text','math','table','chart',
      'playback','diagram','comments','notes'].includes(scope) || !readNotes && scope==='notes' ||
      selector.compareSaved || scope==='slide' && selector.detail) deny();
    const {slide}=selectSlideByIdOrPage(ast.presentation,selector,request.page);
    if(slide.hidden && !readHidden) deny();
  }
  const modificationGate = createPptxModificationGate(currentDocument().initialAst.modifyVerifier);
  const assertEditable = (password?: string) => {
    const conflict = currentDocument().initialAst.identityConflicts?.[0];
    if (conflict) throw new Error(conflict.message);
    return modificationGate(password);
  };
  let sourceEntries = currentDocument().initialEntries;
  const slideImportPreviews = new Map<string, ImportPreview>();
  const playbackSources = new Map<string, ImportPreview & { snapshot: string }>();
  const authorFrames = createFrameProjection();
  const drawings = options.drawingClipboard ?? new PptxDrawingClipboard();
  const clipboard = options.slideClipboard ?? new PptxSlideClipboard();
  let branchIdentityAst: PresentationSnapshot | undefined;
  let history: HistoryItem[] = [];
  let cursor = 0;
  let revision = 0;
  let cleanCursor = 0;
  let savedRevision = 0;
  const liveSignatureParts = () => currentDocument().documentAst.presentation.package.specialParts.signatures;
  let digitalSignatureParts = liveSignatureParts();
  const sourceSigned = digitalSignatureParts.length > 0;
  let savedSigned = sourceSigned;
  let encryptedSource = options.encryptedSource === true;
  const pageCache = createPptxPageCache(options.pageCacheBytes);
  const rules = localSlideRules(options.rules);
  const exports = createPptxExportQueue(pageCache, rules);
  const sessionId = 'pptx:' + randomBytes(16).toString('hex');
  const sourceDigest = sha256Hex(currentDocument().input);

  const snapshot = () => Object.freeze({ ast: currentDocument().documentAst, sourceEntries, revision });
  const restore = (value: TransactionSnapshot) => {
    lastPreflight.delete(currentDocument().documentAst);
    const lineage = retainPptxNodeIdentities(branchIdentityAst ?? currentDocument().documentAst, value.ast);
    branchIdentityAst = lineage === value.ast ? undefined : lineage;
    currentDocument().documentAst = value.ast;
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
  });
  const materializedEntries = () => materializePptxPresentationAst(currentDocument().documentAst, sourceEntries);
  let lastCompilation: Compilation | undefined;
  let lastDelivery: ReturnType<typeof projectPptxDeliveryFormat> | undefined;
  const serializePackage = (archiveMode: string = options.archiveMode ?? 'full') => {
    const { input, documentAst, initialAst, initialEntries } = currentDocument();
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
  const convertedCopy = (targetPath: string) => {
    const { input, documentAst, initialEntries } = currentDocument();
    const packageIdentity = pptxCopyIdentity(targetPath,documentAst.source.format);
    if (!packageIdentity) return;
    if (encryptedSource || sourceSigned || restricted || documentAst.identityConflicts?.length)
      throw new Error('受保护或有标识冲突的演示文稿不能直接更改副本类型。');
    if (!packageIdentity.format.endsWith('m') && documentAst.presentation.package.specialParts.macros.length)
      throw new Error('此文稿包含宏部件，请保留原格式。');
    const derived = freezePptxSnapshot({ ...documentAst, packageIdentity });
    return compilePptxArchive(derived,sourceEntries,initialEntries,{incrementalFrom:input}).bytes;
  };
  const receipts = new Map<string, { fingerprint: string; receipt: Receipt }>();
  // One successful preflight per session. Visibility toggles need no
  // allocated IDs or external inputs, so retain their frozen AST plan too.
  const lastPreflight = new WeakMap<PresentationSnapshot, Preflight>();
  const mutate = (command: PresentationEdit, {
    derived = false, dryRun = false, baseRevision, parentTransactionId, requestId, signal,
    replayClipboard, replayTrackIds, replayModificationIds, recovering = false, checkQuality = false,
  }: MutationOptions = {}) => {
    if (!active) throw new Error('PPTX session is closed');
    assertEditable();
    const parent = history[cursor - 1];
    if (derived && (!parent || baseRevision === undefined || parentTransactionId !== parent.transactionId)) {
      throw new Error('PPTX derived edit requires the current parent transaction and base revision');
    }
    let fingerprint: string | undefined;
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
    const remember = (receipt: Receipt) => {
      if (requestId !== undefined && fingerprint !== undefined) {
        if (receipts.size >= 128) removeOldest(receipts);
        receipts.set(requestId, { fingerprint, receipt });
      }
      return receipt;
    };
    signal?.throwIfAborted();
    const previous = lastPreflight.get(currentDocument().documentAst);
    // The host verifies its own revision before calling native.apply without
    // a baseRevision. An explicit native revision must still match exactly.
    const eligible = (dryRun || previous?.plan) && !derived && !recovering && !checkQuality && !branchIdentityAst &&
      (baseRevision === revision || baseRevision === undefined) && requestId === undefined &&
      !replayClipboard && !replayTrackIds && !replayModificationIds;
    const key = eligible ? pptxPreflightKey(command) : undefined;
    const prepared = key && previous?.key === key && previous.revision === revision &&
      previous.savedRevision === savedRevision ? previous : undefined;
    if (dryRun && prepared) return prepared.result;
    const before = snapshot();
    const historyBefore = history;
    const cleanBefore = cleanCursor;
    // A discarded undo branch reserves its IDs for the next real edit without dirtying a clean snapshot.
    const branch = branchIdentityAst?.retiredIdentities;
    const working = branchIdentityAst ? { ...before, ast: branchIdentityAst } : before;
    // Recovery cannot depend on a clipboard token that expired in another session.
    const captured = new Map<string, ClipboardEntry>();
    const resolveClipboard = ({ clipboardToken, kind, dataBase64 }: PresentationEdit) => {
      if (typeof kind !== 'string' || typeof clipboardToken !== 'string' || dataBase64 !== undefined) throw new TypeError('Invalid PPTX clipboard source');
      const entry = replayClipboard ? replayClipboard.get(clipboardToken)
        : kind === 'presentation.importSlides' ? clipboard.prepared(clipboardToken, sessionId)
        : drawings.read(sessionId, clipboardToken, kind);
      if (!entry || entry.kind !== kind) throw new Error('Missing PPTX drawing snapshot');
      captured.set(clipboardToken, entry);
      return entry;
    };
    // A later edit may refer to a newly allocated row or column by its stable key.
    // Recovery must reproduce those native IDs before replaying the next edit.
    const tracks = tableTrackJournal(replayTrackIds);
    const modifications = drawingRevisionJournal(replayModificationIds);
    const candidate = prepared?.plan ?? applyPptxTransaction(working, command, omitUndefined({
      ...options, signal, derived, dryRun, resolveClipboard, recovering, allocateTableTrack: tracks.allocate,
      allocateModification: modifications.allocate,
    }), baseRevision);
    const trackIds = tracks.finish();
    const modificationIds = modifications.finish();
    signal?.throwIfAborted();
    const { result } = candidate;
    // Validation and edit planning must exactly match a commit. Stop before
    // publishing anything, including branch identity and retry bookkeeping.
    if (dryRun) {
      if (!checkQuality) {
        if (key && !trackIds.length && !modificationIds.length && !captured.size &&
            currentDocument().documentAst === before.ast && revision === before.revision) {
          // Publish only through the ordinary commit path below, including
          // cancellation, history, transaction IDs and revision advancement.
          const plan = key.startsWith('hidden/') && result.changed && candidate.sourceEntries === sourceEntries
            ? candidate : undefined;
          lastPreflight.set(currentDocument().documentAst, { key, revision, savedRevision, result, ...optionalField('plan', plan) });
        }
        return result;
      }
      const quality = comparePptxQuality(before.ast, candidate.ast, signal);
      const source = { ast: before.ast, entries: sourceEntries, snapshot: sessionId + '@' + revision };
      const layout = compareLayout(source, { ...source, ast: candidate.ast }, result.affectedSlideIds ?? [], signal);
      return freezePptxSnapshot({ ...result, quality: { ...quality, layout } });
    }
    if (!result.changed) {
      return remember(Object.freeze({ ...result, revision, ...(derived ? { rollback: () => undefined } : {}) }));
    }
    // The service truncates redo commands when a branch is replaced. Replay
    // must still reserve identities that only those discarded commands issued.
    const replayCommand = (branch || captured.size || trackIds.length || modificationIds.length) && !derived ? freezePptxSnapshot({
      kind: captured.size ? 'pptx.internal.clipboard' : 'pptx.internal.branch',
      ...(branch ? { retiredIdentities: branch } : {}),
      ...(captured.size ? { snapshots: [...captured] } : {}),
      ...(trackIds.length ? { trackIds } : {}),
      ...(modificationIds.length ? { modificationIds } : {}),
      command: structuredClone(command),
    }) : undefined;
    const nextRevision = revision + 1;
    const transactionId = derived && parent ? parent.transactionId : sessionId + '/' + nextRevision;
    const operations: Operation[] = candidate.operations.map(op => {
      if (!op.kind) throw new TypeError('Missing PPTX command kind');
      return { ...op, kind: op.kind, transactionId, revision: nextRevision };
    });
    lastPreflight.delete(currentDocument().documentAst);
    currentDocument().documentAst = candidate.ast;
    branchIdentityAst = undefined;
    revision = nextRevision;
    digitalSignatureParts = liveSignatureParts();
    if (!derived || !parent) {
      if (cleanCursor > cursor) cleanCursor = -1;
      history = history.slice(0, cursor);
      history.push(Object.freeze({ before, after: snapshot(), transactionId, operations }));
      cursor += 1;
      return remember(Object.freeze({ ...result, revision, transactionId, ...(replayCommand ? { replayCommand } : {}) }));
    }
    if (cleanCursor >= cursor) cleanCursor = -1;
    history = history.slice(0, cursor);
    history[cursor - 1] = Object.freeze({ ...parent, after: snapshot(), operations: [...parent.operations, ...operations] });
    const appliedRevision = revision;
    let pendingRollback = true;
    return Object.freeze({
      ...result,
      revision,
      parentTransactionId,
      rollback() {
        if (!pendingRollback) return;
        if (revision !== appliedRevision) throw new Error('PPTX derived rollback revision is stale');
        pendingRollback = false;
        restore(before);
        history = historyBefore;
        cleanCursor = cleanCursor === cursor ? -1 : cleanBefore;
        revision += 1;
      },
    });
  };
  // Resolve only once on the current AST. Never accept an external
  // descriptor or return an array backed by a document-owned buffer.
  const isolatedResource = (resource: NonNullable<ReturnType<typeof pptxPreviewResource>>) => {
    const source = readPptxResourceBytes(currentDocument().documentAst, sourceEntries, resource.id);
    if (!source) throw new Error(`OOXML preview resource was not found: ${resource.id}`);
    const font = isPptxPreviewFontMime(resource.mimeType) ? readPptxEmbeddedFont(source) : undefined;
    return Object.freeze({ bytes: Buffer.from(font?.bytes ?? source), mimeType: resource.mimeType });
  };
  const preview = (previewOptions: PreviewOptions = {}) => {
    previewOptions.signal?.throwIfAborted();
    const { documentAst, initialAst, initialEntries, input } = currentDocument();
    // A reduced session exposes only slide-bounded projections. Whole-deck
    // projections and playback handles would otherwise disclose assets from
    // slides or speaker notes outside the granted scope.
    if ((!readHidden || !readNotes) && (typeof previewOptions.view !== 'string' || !['pptx-agent-ast','pptx-agent-page','pptx-agent-resource',
        'presentation-revision','presentation-print-page'].includes(previewOptions.view)))
      throw new Error('当前授权范围不包含整稿投影或资源。');
    const conflict = documentAst.identityConflicts?.[0];
    if (conflict && (previewOptions.view === 'shape-clipboard' || previewOptions.view === 'slide-clipboard')) {
      throw new Error(conflict.message);
    }
    if (previewOptions.view==='presentation-frame-resize' || previewOptions.view==='presentation-frame-text') {
      assertEditable();
      const {signal}=previewOptions;
      const command=readCommand(previewOptions.command);
      if (!command.kind || !command.slideId || !command.shapeId) throw new TypeError('请选择一个文字框。');
      if (previewOptions.view==='presentation-frame-resize'
          ? command.kind!=='presentation.setShapeTransform' || !command.bounds
          : !['presentation.setShapeTextCharacters','presentation.setShapeText'].includes(command.kind))
        throw new TypeError('请选择一个文字框。');
      const { slideId, shapeId } = command;
      const candidate=applyPptxTransaction(snapshot(),command,omitUndefined({...options,signal,dryRun:true}),revision);
      const source={ast:candidate.ast,entries:candidate.sourceEntries,snapshot:sessionId+'@'+revision};
      const page=createFrameProjection()(source,candidate.ast.presentation,{slideId,shapeId},slideRenderOptions(previewOptions.target,rules))
        .slides.find(slide=>slide.id===slideId);
      signal?.throwIfAborted();
      return {revision,frame:page?.textFrames?.[shapeId]};
    }
    if (previewOptions.view==='presentation-text-fit') {
      assertEditable();
      const {signal}=previewOptions;
      const command=readCommand(previewOptions.command);
      if (!command.kind || !command.slideId || !command.shapeId) throw new TypeError('请选择一个文字框。');
      if (!['presentation.setShapeTextCharacters','presentation.setShapeText','presentation.replaceTextRange'].includes(command.kind))
        throw new Error('请选择单个文本框的文字修改。');
      const before=snapshot();
      const projection=previewOptions.target===undefined ? undefined : slideRenderOptions(previewOptions.target,rules);
      const tryEdit=(edit: PresentationEdit)=>applyPptxTransaction(before,edit,omitUndefined({...options,signal,dryRun:true}),revision);
      const draft=tryEdit(command);
      const target={slideId:command.slideId,shapeId:command.shapeId};
      const measure=(candidate: Draft)=>candidateTextFit({ast:candidate.ast,entries:candidate.sourceEntries,
        snapshot:sessionId+'@'+revision},target,signal,projection);
      const proposed=draft.result.changed && measure(draft);
      if (!proposed || !proposed.resize) return {revision,proposed};
      // Re-run from the committed snapshot, including all normal transform,
      // group, connection and lock checks. Neither candidate is published.
      const combined={kind:'document.batch',commands:[command,proposed.resize]};
      const verified=measure(tryEdit(combined));
      signal?.throwIfAborted();
      if (!verified || verified.temporary || verified.clipped.length || verified.overflow.x || verified.overflow.y ||
          verified.lineCount!==proposed.lineCount || verified.lines.some((line,i)=>line.end!==proposed.lines[i]?.end) ||
          verified.fontIds.some((digest,i)=>digest!==proposed.fontIds[i])) return {revision,proposed};
      return {revision,proposed,verified,combined};
    }
    if (previewOptions.view === 'presentation-playback') {
      const { action, token, resource, snapshot: requested } = previewOptions;
      if (action === 'start') {
        if (requested !== sessionId + '@' + revision) throw new Error('Stale presentation playback revision');
        if (playbackSources.size >= 8) throw new Error('Too many simultaneous slide shows');
        const handle = randomBytes(24).toString('hex');
        // Retain the AST and the matching part store together, even across a later save.
        playbackSources.set(handle, { ast: documentAst, entries: sourceEntries, snapshot: requested });
        return { token: handle, snapshot: requested };
      }
      const frozen = typeof token === 'string' && playbackSources.get(token);
      if (typeof token !== 'string' || !frozen || frozen.snapshot !== requested) throw new Error('Expired presentation playback source');
      if (action === 'stop') {
        playbackSources.delete(token);
        return { snapshot: requested };
      }
      if (action !== 'asset' || typeof resource !== 'string') throw new Error('Invalid playback request');
      const item = pptxPreviewResource(frozen.ast, resource);
      const bytes = item && readPptxResourceBytes(frozen.ast, frozen.entries, item.id);
      if (!bytes) throw new Error('Unavailable presentation playback resource');
      return { snapshot: requested, mime: item.mimeType, base64: Buffer.from(bytes).toString('base64') };
    }
    if (previewOptions.view === 'presentation-revision') return Object.freeze({
      revision, ...(documentAst.presentation.viewProperties.readOnlyRecommended ? { readOnlyRecommended: true } : {}),
    });
    if (previewOptions.view === 'presentation-shape-merge') {
      const { operation, slideId, shapeIds } = previewOptions;
      if (typeof slideId !== 'string' || !strings(shapeIds) || !(operation === 'union' || operation === 'combine' ||
          operation === 'intersect' || operation === 'subtract' || operation === 'fragment')) throw new TypeError('Invalid shape merge operation');
      return { ...previewPptxShapeMerge(documentAst, { kind: 'presentation.mergeShapes', operation, slideId, shapeIds }), revision };
    }
    if (previewOptions.view === 'presentation-theme-preview') {
      const { themePartPath, masterPartPath, component, pageId, designPartPath } = previewOptions;
      const command = { kind: 'presentation.setPresentationTheme', ...optionalField('themePartPath', optionalString(themePartPath)),
        ...(masterPartPath !== undefined ? { ...optionalField('masterPartPath', optionalString(masterPartPath)) } : {}),
        ...(component !== undefined ? { ...optionalField('component', optionalString(component)) } : {}) };
      const temporary = editPptxAstThemeDesign(documentAst, command, sourceEntries);
      previewOptions.signal?.throwIfAborted();
      const { presentation } = projectPptxPresentationAst({ ast: temporary.ast, filePath, revision });
      const page = designPartPath
        ? [...(presentation.masters ?? []), ...(presentation.layouts ?? []), ...(presentation.notesMasters ?? []), ...(presentation.handoutMasters ?? [])]
          .find(part => part.partPath === designPartPath)
        : presentation.slides.find(slide => slide.id === pageId);
      if (!page) throw new Error('PPTX theme preview target was not found');
      const owner = 'master' in page ? page.master : undefined;
      const master = fields(owner) ? presentation.masters?.find(part => part.partPath === owner.partPath) : undefined;
      return { page, master, revision };
    }
    if (previewOptions.view === 'presentation-import-source') {
      const { sourceToken, resource, release } = previewOptions;
      // Keep the imported package as the baseline. Page the native AST comparison
      // against the same two snapshots, without re-importing or exposing restore commands.
      const review = (source: ImportPreview, token: string) => compareVersions(comparisonSource(false),
        { ast: source.ast, entries: source.entries, origin: 'import', snapshot: 'import@' + token },
        omitUndefined({ offset: optionalNumber(previewOptions.offset), limit: 100,
          snapshot: optionalString(previewOptions.snapshot), baselineSnapshot: optionalString(previewOptions.baselineSnapshot) }),
        false, previewOptions.signal, (kind, field) => kind === 'extension' || kind === 'presentation' || kind === 'transform'
          || kind === 'inheritance' || kind === 'slide' || kind === 'shape-ambiguous' || kind === 'slide-ambiguous'
          || kind === 'resource-path' || kind === 'resource-content' || (kind === 'link' && field === 'pictureSources.vectorLink'));
      if (release === true) {
        if (typeof sourceToken === 'string') slideImportPreviews.delete(sourceToken);
        return {};
      }
      if (typeof sourceToken === 'string') {
        const source = slideImportPreviews.get(sourceToken);
        if (!source) throw new Error('The PPTX import preview has expired.');
        if (previewOptions.reviewComparison === true) return { comparison: review(source, sourceToken) };
        if (typeof resource !== 'string') throw new Error('The PPTX import preview resource is unavailable.');
        const descriptor = pptxPreviewResource(source.ast, resource);
        const bytes = descriptor && readPptxResourceBytes(source.ast, source.entries, resource);
        if (!descriptor || !bytes) throw new Error('The PPTX import preview resource is unavailable.');
        return { mime: descriptor.mimeType, base64: Buffer.from(bytes).toString('base64') };
      }
      if (previewOptions.designFor !== undefined) {
        const active=documentAst.presentation.slides.find((s)=>s.id===previewOptions.designFor);
        if (!active) throw new Error('请选择要套用主题的幻灯片。');
        const transaction={ast:documentAst,sourceEntries,revision};
        const opts=omitUndefined({ ...options,signal:previewOptions.signal,dryRun:true });
        const imported=applyPptxTransaction(transaction,{kind:'presentation.importSlides',theme:'source',
          mastersOnly:true,...optionalField('dataBase64', optionalString(previewOptions.dataBase64))},opts,revision);
        const deck=imported.ast.presentation;
        const masters=deck.masters.filter((m)=>!documentAst.presentation.masters.some((old)=>old.partPath===m.partPath));
        const master=masters[optionalNumber(previewOptions.masterIndex)??0];
        if(!master)throw new Error('未找到可用的来源母版。');
        const layouts=deck.layouts.filter((l)=>l.master?.partPath===master.partPath);
        if(!layouts.length)throw new Error('该母版没有可用的版式。');
        const targets=documentAst.presentation.slides.filter((s)=>previewOptions.scope==='all' ||
          (previewOptions.scope==='master'?s.master?.partPath===active.master?.partPath:s.id===active.id));
        const changes: PresentationEdit[]=[];
        for(const page of targets) {
          const old=deck.layouts.find((l)=>l.partPath===page.layout?.partPath);
          const layout=layouts.find((l)=>old?.name&&l.type===old.type&&l.name===old.name)
            ?? layouts.find((l)=>l.type===old?.type) ?? layouts.find((l)=>l.type==='blank') ?? layouts[0];
          if (!layout) throw new Error('该母版没有可用的版式。');
          changes.push({kind:'presentation.setSlideLayout',slideId:page.id,layoutPartPath:layout.partPath,resetColorMap:true});
          if(page.directBackground)changes.push({kind:'presentation.setSlideBackground',slideId:page.id,background:null});
          if(page.showMasterShapes===false)changes.push({kind:'presentation.setSlideMasterShapes',slideId:page.id,showMasterShapes:true});
        }
        const candidate=applyPptxTransaction({...imported,revision},{kind:'document.batch',commands:changes},opts,revision);
        const {presentation}=projectPptxPresentationAst({ast:candidate.ast,filePath,revision});
        const token=nextDocumentGuid();
        slideImportPreviews.set(token,{ast:candidate.ast,entries:candidate.sourceEntries});
        if(slideImportPreviews.size>3)removeOldest(slideImportPreviews);
        return {sourceToken:token,page:presentation.slides.find(s=>s.id===active.id),revision,changes,
          count:targets.length,masters:masters.map((m)=>({name:m.name,theme:m.theme?.name}))};
      }
      const importedBytes = pptxSlideImportBytes(optionalString(previewOptions.dataBase64));
      const { ast, entries } = parsePptxDocument(importedBytes, omitUndefined({ limits: options.readLimits, signal: previewOptions.signal }));
      const { presentation } = projectPptxPresentationAst({ ast, filePath: 'source.pptx' });
      const token = nextDocumentGuid();
      const comparison = previewOptions.reviewComparison === true ? review({ ast, entries }, token) : undefined;
      slideImportPreviews.set(token, { ast, entries });
      if (slideImportPreviews.size > 3) removeOldest(slideImportPreviews);
      if (comparison) return { sourceToken: token, presentation, comparison, revision };
      const position = optionalNumber(previewOptions.position) ?? documentAst.presentation.slides.length;
      const mapping = pptxLayoutMatches(ast.presentation, documentAst.presentation, position);
      return { sourceToken: token, presentation, layoutMatches: ast.presentation.slides.map(s=>s.layout ? mapping.get(s.layout.partPath) : undefined) };
    }
    if (previewOptions.view === 'search') {
      const query = typeof previewOptions.query === 'string' ? previewOptions.query.trim() : '';
      const page = typeof previewOptions.page === 'number' ? previewOptions.page : undefined;
      return { kind: 'pptx.search-projection', revision, matches: searchPptxPresentation(documentAst.presentation, query, page) };
    }
    if (previewOptions.view === 'selection-reference') {
      return Object.freeze({ revision, text: readPptxSelection(documentAst, previewOptions.anchor) });
    }
    if (previewOptions.view === 'pptx-agent-ast' || previewOptions.view === 'pptx-agent-resource' || previewOptions.view === 'pptx-agent-page') {
      const snapshot = previewOptions.savedSource && revision === 0 ? 'source@' + sourceDigest : sessionId + '@' + revision;
      const requestedSelector = readSelector(previewOptions.selector);
      const expected = requestedSelector.snapshot;
      if ((requestedSelector.offset ?? 0) > 0 && !expected) {
        throw new Error('PPTX 分页续读必须携带首次读取的快照 snapshot。');
      }
      if (expected !== undefined && expected !== snapshot) throw new Error('PPTX 快照版本已变更，请从第一页重新读取。');
      const { signal } = previewOptions;
      const current = { ast: documentAst, entries: sourceEntries, snapshot };
      const saved = { ast: currentDocument().savedAst, entries: sourceEntries, snapshot: savedRevision === 0 ? 'source@' + sourceDigest : sessionId + '@' + savedRevision };
      if (requestedSelector.scope!=='playback' && ['timeMs','history'].some(key=>Object.hasOwn(requestedSelector,key)))
        throw new TypeError('时刻和触发历史只能用于放映状态查询。');
      if (['fitProfile','omitMasterDecoration','renderTarget'].some(key=>Object.hasOwn(requestedSelector,key)))
        throw new TypeError('不能直接设置内部排版参数。');
      const selector: DocumentFields & ComparisonOptions = previewOptions.target === undefined ? requestedSelector :
        { ...requestedSelector, ...slideRenderOptions(previewOptions.target, rules) };
      if (selector.compareSaved === true && (selector.baselineSnapshot !== undefined || (selector.offset ?? 0) > 0)
        && selector.baselineSnapshot !== saved.snapshot) throw new Error('保存版本快照已变化，请重新读取。');
      if (['view','password','access','agentAccess','part','partPath','rawXml','includeBytes'].some(key=>Object.hasOwn(selector,key))) {
        throw new Error('PPTX 选择器不能指定内部视图、授权或源部件。');
      }
      checkAgentScope(documentAst,previewOptions);
      if (selector.scope === 'comments' && !readComments) throw new Error('当前会话未授权读取批注正文。');
      if (selector.customShowId !== undefined && (selector.scope !== 'slides' || previewOptions.view !== 'pptx-agent-ast')) {
        throw new TypeError('customShowId 仅用于读取 slides 的放映方案详情。');
      }
      if (selector.indexOnly !== undefined && (typeof selector.indexOnly !== 'boolean' ||
          selector.scope !== 'slides' || previewOptions.view !== 'pptx-agent-ast' || selector.indexOnly && selector.detail === true)) {
        throw new TypeError('indexOnly 仅适用于 slides 页目录，不能同时请求目录和放映详情。');
      }
      if (selector.limit !== undefined && (!Number.isSafeInteger(selector.limit) || selector.limit < 1 || selector.limit > 100)) {
        throw new RangeError('PPTX 查询数量必须为 1 至 100。');
      }
      if (previewOptions.view === 'pptx-agent-resource') {
        const path = previewOptions.resource;
        const descriptor = typeof path === 'string' && pptxPreviewResource(documentAst, path);
        if (!descriptor || !descriptor.mimeType.startsWith('image/')) throw new Error('当前快照中找不到该图像资源。');
        return Object.freeze({ snapshot, revision, resourceId:path, ...isolatedResource(descriptor) });
      }
      if (previewOptions.view === 'pptx-agent-page') {
        const requested = revision;
        const publish = (image: CachedPage) => {
          signal?.throwIfAborted();
          if (active?.documentAst !== current.ast || revision !== requested || (selector.compareSaved && currentDocument().savedAst !== saved.ast)) {
            throw new Error('PPTX 快照版本已变更，请从第一页重新读取。');
          }
          const slide = current.ast.presentation.slides[image.metadata.page - 1];
          if (!slide) throw new Error('PPTX page image has no matching slide');
          return { snapshot, revision: requested, ...image, metadata: { ...image.metadata, review: agentPageReview(slide, image.metadata) } };
        };
        if (previewOptions.deferred && signal) return pageCache.renderAsync(current, saved, selector, signal).then(publish);
        return publish(pageCache.render(current, saved, selector, signal));
      }
      if (selector.scope === 'plan') {
        if (previewOptions.savedSource) throw new Error('请在已打开的演示文稿上预检编辑方案。');
        const pptx = editPlan(documentAst.presentation, omitUndefined({ ...selector, page: selector.page ?? optionalNumber(previewOptions.page) }),
          (command, opts) => session.preflight(command, omitUndefined({ ...opts, baseRevision: revision, signal })),
          target => {
            const page = inspectPage(current, saved, { scope: 'layout', ...target }, undefined, signal);
            return 'boxes' in page ? page.boxes.items[0] : undefined;
          });
        return { snapshot, revision, kind: 'pptx.ast-selection', pptx };
      }
      if (selector.scope === 'delivery') {
        // Never materialize parts or compile a package for an Agent read.
        // Only project explicit validation evidence for this AST revision.
        const format = lastDelivery?.summary.revision === revision ? lastDelivery : undefined;
        return { snapshot, revision, kind: 'pptx.ast-selection',
          pptx: deliveryReport(current, saved, omitUndefined({ ...selector, page: selector.page ?? optionalNumber(previewOptions.page) }), signal, format, pageCache) };
      }
      if (selector.scope === 'comparison') {
        if (selector.against !== undefined) throw new Error('需要通过文档服务授权比较稿。');
        return compare(omitUndefined({ ...selector, page: selector.page ?? optionalNumber(previewOptions.page) }), previewOptions.savedSource === true, undefined, signal);
      }
      if (selector.scope === 'layout' || selector.scope === 'region' && selector.detail === true) {
        return { snapshot, revision, kind: 'pptx.ast-selection', pptx: pageCache.inspect(current, saved, selector, optionalNumber(previewOptions.page), signal) };
      }
      return Object.freeze({
        snapshot,
        ...readPptxAgentView(documentAst, previewOptions.selector, previewOptions.page),
        revision,
      });
    }
    if (previewOptions.view === 'presentation-timing-structure') {
      const slide = documentAst.presentation.slides.find(({ id }: { id: string }) => id === previewOptions.slideId);
      if (!slide) throw new Error('PPTX slide was not found: ' + previewOptions.slideId);
      return { ...inspectPptxTimingAst(slide, { query: previewOptions.query, offset: previewOptions.offset }), revision };
    }
    if (previewOptions.view === 'shape-clipboard') {
      if (!active) throw new Error('PPTX session is closed');
      const { native, purpose = 'copy', slideId, shapeIds } = previewOptions;
      if (typeof slideId !== 'string' || !strings(shapeIds) ||
          purpose !== 'animation' && purpose !== 'format' && purpose !== 'copy') throw new TypeError('Invalid PPTX drawing selection');
      if (native && purpose !== 'copy' && (!['animation', 'format'].includes(purpose) || shapeIds?.length !== 1)) {
        throw new TypeError('PPTX painting requires one source object and a valid brush');
      }
      const parts = documentAst === initialAst ? sourceEntries : pptxClipboardParts(documentAst, sourceEntries, [slideId]);
      if (!native) return capturePptxShapes(parts, documentAst, { slideId, shapeIds, purpose, includeTiming: previewOptions.includeTiming !== false });
      const capture = capturePptxShapes(parts, documentAst, {
        slideId, shapeIds, purpose, native:true, includeTiming: purpose === 'copy' ? previewOptions.includeTiming !== false : purpose === 'animation',
      });
      if (!('fragment' in capture)) throw new Error('Missing native PPTX drawing fragment');
      const { fragment, ...summary } = capture;
      return { ...summary, token: drawings.capture(sessionId, purpose, fragment) };
    }
    if (previewOptions.view === 'slide-clipboard') {
      const { token, slideIds, sameDocument } = previewOptions;
      if (!active) throw new Error('PPTX session is closed');
      if (token !== undefined && typeof token !== 'string') throw new TypeError('Invalid PPTX slide clipboard token');
      if (token !== undefined) return clipboard.read(token, sessionId, sameDocument === true, previewOptions.native === true);
      const available = new Set(documentAst.presentation.slides.map((slide) => slide.id));
      if (!strings(slideIds) || !slideIds.length || new Set(slideIds).size !== slideIds.length
          || !slideIds.every(id => available.has(id))) throw new TypeError('请选择有效的幻灯片。');
      const ids = [...slideIds];
      const entries = sourceEntries;
      const key = clipboard.capture(sessionId, (local, native) => {
        if (local && documentAst === active?.documentAst) return { duplicateIds: ids, revision };
        // Only the fragment, never the original package, can leave the session.
        const parts = documentAst === initialAst ? entries : pptxClipboardParts(documentAst, entries, ids);
        if (native) {
          const selected = selectedPptxSlideParts(parts, ids);
          const size = [...selected.values()].reduce((sum, bytes) => sum + bytes.byteLength, 0);
          if (size > 60 * 1024 * 1024) throw new RangeError('所选幻灯片及其资源超过 60 MiB，请减少复制页数。');
          return { parts: [...selected].map(([path, bytes]) => [path, Buffer.from(bytes).toString('base64')]) };
        }
        const bytes = compilePptxSlideFragment(parts, ids);
        if (bytes.byteLength > maxPptxSlideImportBytes) throw new RangeError('所选幻灯片及其资源超过 20 MiB，请减少复制页数。');
        return { slideNumbers: ids.map((_, index) => index + 1), dataBase64: Buffer.from(bytes).toString('base64') };
      });
      return { token: key, count: ids.length };
    }
    if (previewOptions.view === 'svg-paint') {
      const {slideId, shapeId, resourceId, sourceHash, paint, targets} = previewOptions;
      if (typeof slideId !== 'string' || typeof shapeId !== 'string') throw new TypeError('Invalid PPTX icon selection');
      return previewPptxSvgPaint(documentAst, sourceEntries,
        { slideId, shapeId, ...optionalField('resourceId', optionalString(resourceId)), sourceHash, paint, targets });
    }
    if (previewOptions.view === 'presentation-save-copy' && typeof previewOptions.publish === 'function') {
      if (typeof previewOptions.targetPath !== 'string') throw new TypeError('Invalid PPTX copy destination');
      const converted = convertedCopy(previewOptions.targetPath);
      if (converted) previewOptions.publish(converted);
      return { converted: !!converted };
    }
    if (previewOptions.view==='presentation-handoff') {
      if(!/\.pptx$/iu.test(filePath)||encryptedSource||sourceSigned||restricted){
        throw new Error('仅支持有完整读取权限的未签名、未加密 PPTX。');
      }
      const { publish } = previewOptions;
      return previewPresentationHandoff(documentAst, serializePackage, publish);
    }
    if (previewOptions.view === 'presentation-assembly' && typeof previewOptions.publish === 'function') {
      if (!/\.pptx$/iu.test(filePath) || encryptedSource || sourceSigned || restricted) {
        throw new Error('拆分与合并仅支持有完整读取权限的未签名、未加密 PPTX。');
      }
      assertEditable();
      const { pictures, groups, pages, signal } = previewOptions;
      let result: Uint8Array | ReturnType<typeof selectPresentationPages>;
      if (pictures) {
        if (!strings(pictures) || !integers(pages)) throw new TypeError('请选择有效的演示文稿页码。');
        result = picturePresentation(documentAst, pages, pictures, signal);
      } else if (groups) {
        if (!pageGroups(groups)) throw new TypeError('Invalid PPTX presentation groups');
        result = assemblePresentation(groups, signal);
      } else {
        if (!integers(pages)) throw new TypeError('请选择有效的演示文稿页码。');
        result = selectPresentationPages(documentAst, sourceEntries, pages, documentAst === initialAst);
      }
      previewOptions.signal?.throwIfAborted();
      previewOptions.publish(result);
      return { revision };
    }
    if (previewOptions.view === 'presentation-compression') {
      if (!/\.pptx$/iu.test(filePath) || encryptedSource || sourceSigned || restricted) {
        throw new Error('仅支持有完整读取权限的未签名、未加密 PPTX。');
      }
      assertEditable();
      const compile = (candidate: Draft) => compilePptxArchive(candidate.ast, candidate.sourceEntries, initialEntries,
        options.archiveMode === 'incremental' ? { incrementalFrom: input } : {}).bytes;
      const draft = snapshot();
      const baseline = documentAst === initialAst && sourceEntries === initialEntries ? input : compile(draft);
      if (!compressionSettings(previewOptions.settings)) throw new TypeError('压缩参数无效。');
      const { bytes, commands, ...summary } = compressPresentation(draft,previewOptions.settings,baseline,compile,previewOptions.signal);
      previewOptions.signal?.throwIfAborted();
      if (!previewOptions.output) return { ...summary, revision };
      if (summary.state !== 'ready' || previewOptions.confirmation !== summary.confirmation) {
        throw new Error('文稿或压缩设置已变化，请重新试算。');
      }
      if (previewOptions.output === 'apply') return { revision, commands };
      if (previewOptions.output !== 'copy') throw new TypeError('Unknown compression output');
      return { revision, base64:Buffer.from(bytes).toString('base64'),
        name:(filePath.split(/[\\/]/u).pop() ?? filePath).replace(/\.pptx$/iu,'-压缩副本.pptx') };
    }
    if (previewOptions.view === 'presentation-delivery-plan' || previewOptions.view === 'presentation-export-copy') {
      if (!/\.pptx$/iu.test(filePath) || encryptedSource || sourceSigned || restricted) {
        throw new Error('仅支持有完整读取权限的未签名、未加密 PPTX。');
      }
      assertEditable();
      const draft = snapshot();
      const plan = planDeliveryCopy(draft, sessionId + '@' + revision, previewOptions.selection, measurePageText, previewOptions.signal);
      if (previewOptions.view === 'presentation-delivery-plan') return plan.preview;
      if (plan.preview.confirmation !== previewOptions.confirmation) throw new Error('文稿或清理范围已变化，请重新检查交付影响。');
      const candidate = prepareDeliveryCopy(draft, plan, measurePageText, previewOptions.signal);
      previewOptions.signal?.throwIfAborted();
      const compiled = compilePptxArchive(candidate.ast, candidate.sourceEntries, initialEntries);
      previewOptions.signal?.throwIfAborted();
      return { name: (filePath.split(/[\\/]/u).pop() ?? filePath).replace(/\.pptx$/iu, '-交付副本.pptx'),
        mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
        base64: Buffer.from(compiled.bytes).toString('base64'), revision };
    }
    if (previewOptions.view === 'presentation-print-page') {
      const version = sessionId + '@' + revision;
      if (previewOptions.snapshot !== version) throw new Error('打印快照已变化，请重新打开打印预览。');
      const slideId = previewOptions.slideId;
      if (typeof slideId !== 'string' || !slideId) throw new Error('打印请求缺少页面标识。');
      checkAgentScope(documentAst,{view:'pptx-agent-page',selector:{slideId}});
      const source = { ast: documentAst, entries: sourceEntries, snapshot: version };
      const { width, height } = documentAst.presentation.slideSize;
      const pixels = Math.max(1, Math.round(1920 * Math.min(1, width / height)));
      const publish = (image: CachedPage) => {
        if (!active || sessionId + '@' + revision !== version) throw new Error('打印快照已变化，请重新打开打印预览。');
        const { metadata } = image;
        if (metadata.incomplete) throw new Error('页面资源不完整，无法生成打印画面。' + metadata.limitations.slice(0, 8).join('、'));
        return { revision, snapshot: version, slideId, layoutHash: metadata.layoutHash, sha256: metadata.sha256,
          limitations: metadata.limitations, base64: Buffer.from(image.bytes).toString('base64') };
      };
      if (previewOptions.deferred) {
        let result: CachedPage | undefined;
        return session.exportPages({ snapshot: version, slideIds: [slideId], width: pixels, ...optionalField('signal', previewOptions.signal), target: previewOptions.target },
          page => { result = page }).then(() => {
            if (!result) throw new Error('Missing PPTX print image');
            return publish(result);
          });
      }
      return publish(pageCache.render(source, source, { slideId, output: 'print', width: pixels, ...slideRenderOptions(previewOptions.target, rules) }, previewOptions.signal));
    }
    if (previewOptions.view === 'presentation-export-pictures') {
      const { slideId, shapeIds, picturePositions: positions, adjustment, format, names, prefix, start, interval } = previewOptions;
      if (positions !== undefined && !picturePositions(positions)) throw new TypeError('Expected slide and picture identifiers');
      if (adjustment !== undefined && !fields(adjustment)) throw new TypeError('Invalid picture adjustment');
      const selection = exportPptxPictureSelection(documentAst, sourceEntries, {
        slideId, shapeIds, ...omitUndefined({ picturePositions: positions, adjustment, format: optionalString(format),
        names: optionalString(names), prefix: optionalString(prefix), start: optionalNumber(start), interval: optionalNumber(interval) }),
      });
      return { ...selection, revision };
    }
    if (previewOptions.view === 'presentation-attachment') {
      const slide = documentAst.presentation.slides.find(({ id }: { id: string }) => id === previewOptions.slideId);
      if (typeof previewOptions.shapeId !== 'string') throw new Error('The selected embedded attachment is unavailable.');
      const embedded = embeddedSlideObject(slide?.directElements ?? slide?.elements, previewOptions.shapeId);
      const part = embedded?.kind === 'embedded' && embedded.sourcePartPath;
      const source = part && readPptxResourceBytes(documentAst, sourceEntries, part);
      const bytes = source && compileWorkbook(source, documentAst.embeddedWorkbookEdits?.[part]);
      if (!bytes) throw new Error('The selected embedded attachment is unavailable.');
      const file = embedded.programId === 'Package' ? readOfficeFileAttachment(bytes) : undefined;
      return { name: file?.name ?? part.split('/').at(-1), base64: Buffer.from(file?.bytes ?? bytes).toString('base64') };
    }
    if (previewOptions.view === 'presentation-dependencies' || previewOptions.view === 'presentation-dependency-bundle') {
      const { view, selected } = previewOptions;
      if (view === 'presentation-dependencies') return previewPptxDependencies(documentAst, sourceEntries, filePath, {view});
      if (selected !== undefined && !selectedDependencies(selected)) {
        throw new Error('Each selected dependency needs current bytes and confirmed redistribution rights');
      }
      return previewPptxDependencies(documentAst, sourceEntries, filePath, {view, ...optionalField('selected', selected)});
    }
    const verifier = documentAst.modifyVerifier?.kind;
    const projected=projectPptxPresentationAst({ ast: documentAst, filePath, revision, ...optionalField('resourceUrlBuilder', previewOptions.resourceUrlBuilder) });
    const presentation=previewOptions.authorFrames ? authorFrames({ast:documentAst,entries:sourceEntries,
      snapshot:sessionId+'@'+revision},projected.presentation,undefined,slideRenderOptions(previewOptions.target,rules)) : projected.presentation;
    return { ...projected, presentation,
      ...(verifier === 'hash' || verifier === 'unsupported' ? { modificationProtection: verifier } : {}),
      snapshot: sessionId + '@' + revision };
  };
  // The private token retains the frozen root while an ordinary write is
  // in flight. An intervening edit or undo cannot acknowledge a newer root.
  const pendingOutputs=new WeakMap<object, { ast: PresentationSnapshot; cursor: number; revision: number }>();
  const outputReceipt=()=>{
    const token=Object.freeze({revision});
    pendingOutputs.set(token,{ast:currentDocument().documentAst,cursor,revision});
    return token;
  };
  const markSaved = (ast: PresentationSnapshot, position: number, version: number) => {
    const source = currentDocument();
    lastPreflight.delete(source.documentAst);
    source.savedAst = ast;
    savedRevision = version;
    cleanCursor = (position === 0 ? source.initialAst : history[position - 1]?.after.ast) === ast ? position : -1;
    savedSigned = ast.presentation.package.specialParts.signatures.length > 0;
  };
  const restoreCleanCursor = () => {
    if (!active) throw new Error('PPTX session is closed');
    markSaved(currentDocument().documentAst,cursor,revision);
  };
  const acceptSaved = (receipt: unknown) => {
    if (!active) throw new Error('PPTX session is closed');
    if (typeof receipt !== 'object' || !receipt) throw new Error('PPTX saved revision is stale');
    const pending=pendingOutputs.get(receipt);
    if (!pending) throw new Error('PPTX saved revision is stale');
    pendingOutputs.delete(receipt);
    markSaved(pending.ast,pending.cursor,pending.revision);
  };

  const comparisonSource = (savedSource = false) => {
    const { documentAst, initialAst } = currentDocument();
    return { ast: documentAst, entries: sourceEntries, sourceDigest, initialSlides: initialAst.presentation.slides, revision, readComments, restricted, canCompare: readHidden && readNotes, origin: savedSource ? 'path' : 'id',
      snapshot: savedSource && revision === 0 ? 'source@' + sourceDigest : sessionId + '@' + revision };
  };
  const compare = (selector: ComparisonOptions & {against?: DocumentFields}, savedSource = false, other?: NativeSession, signal?: AbortSignal) => {
    signal?.throwIfAborted();
    if (!readHidden || !readNotes) throw new Error('当前授权范围不包含整稿比较。');
    const live = comparisonSource(savedSource);
    const base: ComparisonSource | undefined = other ? comparisonSources.get(other)?.(selector.against?.path !== undefined) : {
      ast: currentDocument().savedAst, entries: sourceEntries, origin: 'saved', snapshot: savedRevision ? sessionId + '@' + savedRevision : 'source@' + sourceDigest,
    };
    if (base?.restricted && !base.canCompare) throw new Error('对照稿禁止整稿比较。');
    if (!base) throw new Error('无法读取另一份演示文稿的快照。');
    const pptx = compareVersions(live, base, selector, !other || other === session || base.sourceDigest === sourceDigest && (!revision || base.revision === 0), signal);
    for (const item of pptx.differences.items) {
      if (!item.restore) continue;
      if (savedSource) { delete item.restore; continue }
      try {
        const receipt = session.preflight(item.restore.command, { baseRevision: revision, ...optionalField('signal', signal) });
        item.restore = { ...item.restore, baseRevision: revision, changedNodeIds: receipt.changedNodeIds, validated: true };
      } catch (error) {
        signal?.throwIfAborted();
        delete item.restore;
        item.conflict = error instanceof Error ? error.message : String(error);
      }
    }
    return { kind: 'pptx.ast-selection', revision, snapshot: live.snapshot, pptx };
  };
  // Pin the expected source *before* an asynchronous provider runs. A
  // cached reply from another session (even at the same revision), a saved
  // path response, or a missing provenance marker cannot pass as a live read.
  function projectionGuard(request: DocumentFields) {
    if (typeof request.view !== 'string' || !request.view.startsWith('pptx-agent-')) return;
    const { snapshot, revision: requestedRevision } = comparisonSource(request.savedSource === true);
    const selector = readSelector(request.selector);
    const scope = selector.scope ?? defaultPptxAgentScope(selector,request.page);
    const ast = request.view === 'pptx-agent-ast';
    const page = request.view === 'pptx-agent-page';
    const image = request.view === 'pptx-agent-resource';
    const { presentation } = currentDocument().documentAst;
    const target = page ? selectSlideByIdOrPage(presentation, selector, request.page) : undefined;
    const size = page ? pptxPagePixels(presentation.slideSize, selector) : undefined;
    const resourceId = request.resource;
    return (result: unknown) => {
      if (active && revision !== requestedRevision) {
        throw Object.assign(new Error('PPTX 读取结果与请求的 AST 快照或范围不符，请重新读取。'),
          { code:'pptx-stale-projection' });
      }
      if (!active || !fields(result) || result.snapshot !== snapshot || result.revision !== requestedRevision ||
          ast && (result.kind !== 'pptx.ast-selection' || !fields(result.pptx) || result.pptx.scope !== scope) ||
          image && (result.resourceId !== resourceId || typeof result.mimeType !== 'string' || !result.mimeType.startsWith('image/')) ||
          page && (!target || !size || !fields(result.metadata) || result.metadata.slideId !== target.slide.id || result.metadata.page !== target.position+1 ||
            result.metadata.width !== size.width || result.metadata.height !== size.height || result.mimeType !== 'image/png')) {
        throw new Error('PPTX 读取结果与请求的 AST 快照或范围不符，请重新读取。');
      }
    };
  }
  const session = {
    state,
    compare,
    projectionGuard,
    canComparePresentation: () => readHidden && readNotes,
    compatibility(request: ReviewContext, canvas: boolean) {
      let writable=true;
      try { assertEditable() } catch { writable=false }
      return reviewPresentation({draft:snapshot(),version:sessionId+'@'+revision,...optionalField('rules', rules),canvas,restricted,hidden:readHidden,writable,
      },request);
    },
    checkSave(operation: 'save' | 'original-copy') {
      // An unchanged copy retains the complete source package and its edit policy.
      // No edit grant is issued. The recipient must authenticate independently.
      if (operation === 'original-copy' && currentDocument().documentAst === currentDocument().initialAst) return;
      assertEditable();
      if(currentDocument().documentAst!==currentDocument().initialAst && digitalSignatureParts.length)
        throw new Error('签名演示文稿需要先明确移除数字签名。');
    },
    lastCompilation: () => lastCompilation,
    pageCacheStats: pageCache.stats,
    activeExports: exports.size,
    async exportPages(request: Parameters<typeof exports.stream>[2], write: Parameters<typeof exports.stream>[3]) {
      if (!active) throw new Error('PPTX session is closed');
      const source = { ast: currentDocument().documentAst, entries: sourceEntries, snapshot: sessionId + '@' + revision };
      if(!readHidden && list(request.slideIds)) for(const slideId of request.slideIds)
        checkAgentScope(currentDocument().documentAst,{view:'pptx-agent-page',selector:{slideId}});
      return exports.stream(source, revision, request, write);
    },
    retainedState: () => ({ history:history.length, receipts:receipts.size, pages:pageCache.stats().count,
      parts:sourceEntries.size, inputBytes:active?.input.byteLength ?? 0, imports:slideImportPreviews.size }),
    clearPageCache({ fonts = false } = {}) {
      pageCache.clear();
      if (fonts) resetPptxFontIndex();
    },
    assertEditable,
    ast: () => active?.documentAst,
    preflight: (command: PresentationEdit, { baseRevision = revision, signal, checkQuality }: { baseRevision?: number; signal?: AbortSignal; checkQuality?: boolean } = {}) =>
      mutate(command, omitUndefined({ dryRun: true, baseRevision, signal, checkQuality })),
    apply: (command: PresentationEdit, { baseRevision, requestId, signal }: { baseRevision?: number; requestId?: string; signal?: AbortSignal } = {}) => mutate(command, omitUndefined({ baseRevision, requestId, signal })),
    replay(record: DocumentFields) {
      if (record.kind !== 'pptx.internal.branch' && record.kind !== 'pptx.internal.clipboard') return mutate(readCommand(record), { recovering: true });
      const { retiredIdentities, trackIds, modificationIds } = record;
      if (trackIds !== undefined && !integers(trackIds)) throw new TypeError('Invalid PPTX track identity list');
      if (retiredIdentities !== undefined && !retiredNodes(retiredIdentities) ||
          modificationIds !== undefined && !integers(modificationIds)) {
        throw new TypeError('Invalid PPTX identity history');
      }
      const command = readCommand(record.command);
      const replayClipboard = record.kind === 'pptx.internal.clipboard' ? readClipboard(record.snapshots) : undefined;
      const previous = branchIdentityAst;
      if (retiredIdentities) branchIdentityAst = retainPptxNodeIdentities({ ...currentDocument().documentAst, retiredIdentities }, currentDocument().documentAst);
      try { return mutate(command, omitUndefined({ baseRevision: revision, replayClipboard, replayTrackIds: trackIds,
        replayModificationIds: modificationIds, recovering: true })); }
      catch (error) { branchIdentityAst = previous; throw error; }
    },
    applyDerived: (command: PresentationEdit, { baseRevision, parentTransactionId, signal }: { baseRevision?: number; parentTransactionId?: string; signal?: AbortSignal } = {}) =>
      mutate(command, omitUndefined({ derived: true, baseRevision, parentTransactionId, signal })),
    undo() {
      if (cursor === 0) return false;
      assertEditable();
      const item = history[cursor - 1];
      if (!item) return false;
      restore(item.before);
      cursor -= 1;
      revision += 1;
      return true;
    },
    redo() {
      if (cursor >= history.length) return false;
      assertEditable();
      const item = history[cursor];
      if (!item) return false;
      restore(item.after);
      cursor += 1;
      revision += 1;
      return true;
    },
    encrypted() { return encryptedSource; },
    serialize({ archiveMode }: { archiveMode?: string } = {}) {
      if (encryptedSource) throw new Error('This session came from an encrypted source; use serializeEncrypted to avoid exposing plaintext');
      return serializePackage(archiveMode);
    },
    save() {
      if (encryptedSource) throw new Error('This session came from an encrypted source; use saveEncrypted to avoid silently writing plaintext');
      const output = serializePackage();
      acceptSaved(outputReceipt());
      return output;
    },
    serializeEncrypted(encryptionOptions: EncryptionOptions = {}) {
      return encryptOfficeOpenXmlPackage(serializePackage(), {
        ...encryptionOptions, packIri: true,
        cryptography: encryptionOptions.cryptography ?? options.cryptography ?? officeCryptography,
        entropy: encryptionOptions.entropy ?? options.entropy ?? officeEntropy,
      });
    },
    saveEncrypted(encryptionOptions: EncryptionOptions = {}) {
      const output = session.serializeEncrypted(encryptionOptions);
      acceptSaved(outputReceipt());
      encryptedSource = true;
      return output;
    },
    saveAs(targetPath: string) {
      if (!/\.(?:pptx|pptm|potx|potm|ppsx|ppsm)$/iu.test(targetPath)) throw new Error(`Cannot save PPTX session as ${targetPath}`);
      return convertedCopy(targetPath) ?? session.save();
    },
    restoreCleanCursor,
    acceptSaved,
    outputReceipt,
    preview,
    inspectPackage(request: DocumentFields, signal?: AbortSignal) {
      signal?.throwIfAborted();
      const { documentAst, initialAst, physicalEntries } = currentDocument();
      if (request.section === 'change-targets' || request.section === 'legacy-comment-targets') {
        return { ...inspectPptxChangeTargets(documentAst, request, signal), revision, outputSnapshot: sessionId + '@' + revision };
      }
      const report = { ...inspectPptxSourceEntries(materializedEntries(), filePath, physicalEntries, request, signal,
        initialAst.presentation.slides[0]?.id !== documentAst.presentation.slides[0]?.id),
        revision, outputSnapshot: sessionId + '@' + revision, basis: 'compiled-parts' };
      if (report.section !== 'signatures') return report;
      const signatureState = digitalSignatureParts.length ? 'present' : !sourceSigned ? 'unsigned'
        : savedSigned ? 'removal-pending' : 'removed';
      return { ...report, signatureState };
    },
    async validateSchema(request: DocumentFields, signal?: AbortSignal) {
      signal?.throwIfAborted();
      const { documentAst, initialEntries } = currentDocument();
      const snapshotRevision = revision;
      const purpose = request.purpose ?? 'working';
      if (purpose !== 'source' && purpose !== 'working' && purpose !== 'delivery') throw new Error('未知的演示文稿验证范围。');
      if (purpose === 'delivery' && request.archiveMode !== undefined && typeof request.archiveMode !== 'string') throw new TypeError('Unknown PPTX archive compilation mode');
      const artifact = purpose === 'delivery' ? serializePackage(typeof request.archiveMode === 'string' ? request.archiveMode : undefined) : undefined;
      const archiveMode = lastCompilation?.archiveMode;
      const slides = documentAst.presentation.slides;
      const operations = artifact && history.slice(0, cursor).flatMap(item => item.operations);
      const entries = artifact ?? (purpose === 'source' ? initialEntries : materializedEntries());
      const result = await validatePptxSchema(entries, request, signal, initialEntries);
      signal?.throwIfAborted();
      const version = { revision: snapshotRevision, outputSnapshot: sessionId + '@' + snapshotRevision };
      if (!artifact) return { ...result, ...version, basis: purpose === 'source' ? 'opened-package' : 'compiled-parts' };
      const sha256 = sha256Hex(artifact);
      if (!archiveMode || !operations) throw new Error('Missing PPTX compilation receipt');
      if (typeof result.edition !== 'string') throw new TypeError('Invalid PPTX schema edition');
      const delivery = projectPptxDeliveryFormat({ ...result, edition: result.edition }, slides, operations, { ...version, sourceHash: sourceDigest, sha256, archiveMode });
      if (active && revision === snapshotRevision) lastDelivery = delivery;
      return { ...result, ...version, basis: 'serialized-package', sha256, delivery };
    },
    readPart(partPath: string) {
      const normalized = normalizePartPath(partPath);
      if (!normalized) throw new Error(`Invalid OOXML part path: ${partPath}`);
      const bytes = materializedEntries().get(normalized);
      if (!bytes) throw new Error(`OOXML part is missing: ${partPath}`);
      return Buffer.from(bytes);
    },
    readPreviewResource(resourceId: string) {
      const resource = pptxPreviewResource(currentDocument().documentAst, resourceId);
      if (resource) return isolatedResource(resource);
      if (!resourceId || normalizePartPath(resourceId) !== resourceId) {
        throw new Error(`Invalid OOXML preview resource path: ${resourceId}`);
      }
      throw new Error(`OOXML preview resource was not found: ${resourceId}`);
    },
    entries: () => new Map([...materializedEntries()].map(([path, bytes]) => [path, Buffer.from(bytes)])),
    close() {
      if (!active) return;
      exports.close();
      comparisonSources.delete(session);
      receipts.clear();
      lastPreflight.delete(currentDocument().documentAst);
      pageCache.clear();
      slideImportPreviews.clear();
      playbackSources.clear();
      drawings.detach(sessionId, !!options.drawingClipboard);
      clipboard.detach(sessionId, !!options.slideClipboard);
      lastCompilation = undefined;
      lastDelivery = undefined;
      active = undefined;
      sourceEntries = new Map<string, Uint8Array>();
      branchIdentityAst = undefined;
      history = [];
      cursor = 0;
      cleanCursor = 0;
      digitalSignatureParts = Object.freeze([]);
    },
  };
  comparisonSources.set(session, comparisonSource);
  return Object.freeze(session);
}

export async function createPptxDocumentSessionWithPassword(filePath: string, input: Uint8Array, options: SessionOptions & EncryptionOptions = {}) {
  const { password, maxDecryptedBytes, maxEncryptedBytes, maxSpinCount, cryptography = officeCryptography, ...rest } = options;
  const decrypted = await decryptOfficeOpenXmlPackage(input, omitUndefined({
    password, packIri: true,
    cryptography,
    ...(maxDecryptedBytes === undefined ? {} : { maxDecryptedBytes }),
    ...(maxEncryptedBytes === undefined ? {} : { maxEncryptedBytes }),
    ...(maxSpinCount === undefined ? {} : { maxSpinCount }),
  }));
  return openPptxDocumentSession(filePath, decrypted, { ...rest, cryptography, encryptedSource: true });
}
