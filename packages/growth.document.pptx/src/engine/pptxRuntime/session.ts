import type { PresentationEdit, PresentationSnapshot } from './presentationTypes.js';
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
const comparisonSources = new WeakMap();
const officeCryptography = { createCipheriv, createDecipheriv, createHash, createHmac, timingSafeEqual };
const officeEntropy = { bytes: randomBytes };

function embeddedSlideObject(shapes: any[], id: string): any {
  for (const shape of shapes ?? []) {
    if (shape.id === id && shape.type === 'embedded-object') return shape.embeddedObject;
    const nested = shape.children && embeddedSlideObject(shape.children, id);
    if (nested) return nested;
  }
}

function sessionInput(filePath: string, input: any, signal?: AbortSignal) {
  signal?.throwIfAborted();
  if (!/\.(?:pptx|pptm|potx|potm|ppsx|ppsm)$/iu.test(filePath)) throw new Error('PPTX document session requires a PowerPoint OOXML file');
  return Buffer.from(input);
}

export function createPptxDocumentSession(filePath: string, input: any, { signal, ...options }: {signal?: AbortSignal; [name: string]: any} = {}) {
  const bytes = sessionInput(filePath, input, signal);
  return attachSession(filePath, bytes, options, parsePptxDocument(bytes, { limits: (options as { readLimits: any }).readLimits, signal }));
}

export async function openPptxDocumentSession(filePath: string, input: any, { signal, ...options }: {signal?: AbortSignal; [name: string]: any} = {}) {
  if (!signal) return createPptxDocumentSession(filePath, input, options);
  const bytes = sessionInput(filePath, input, signal);
  const parsed = await openPptxDocument(bytes, { limits: (options as { readLimits: any }).readLimits, signal });
  signal.throwIfAborted();
  return attachSession(filePath, bytes, options, parsed);
}

function attachSession(filePath: string, input: Uint8Array, options: Record<string, any> & { drawingClipboard?: PptxDrawingClipboard, slideClipboard?: PptxSlideClipboard }, { ast: initialAst, entries: initialEntries, physicalEntries: sourcePhysicalEntries }: Record<string, any>) {
  // A host may withhold review text. A selector is supplied by the reader
  // and must never be able to raise the host's access level.
  const readComments = options.agentAccess?.comments !== false;
  const readHidden = options.agentAccess?.hiddenSlides !== false;
  const readNotes = options.agentAccess?.notes !== false;
  const restricted = !readComments || !readHidden || !readNotes;
  function checkAgentScope(ast: PresentationSnapshot, request: Record<string, any>) {
    if (readNotes && readHidden) return;
    const selector=request.selector ?? {};
    const scope=request.view==='pptx-agent-page' ? 'page' : selector.scope ?? defaultPptxAgentScope(selector,request.page);
    const deny=()=>{ throw new Error('当前授权范围不包含所选内容或其派生结果。') };
    if(request.view==='pptx-agent-resource' || !['page','layout','region','slide','shape','text','math','table','chart',
      'playback','diagram','comments','notes'].includes(scope) || !readNotes && scope==='notes' ||
      selector.compareSaved || scope==='slide' && selector.detail) deny();
    const {slide}=selectSlideByIdOrPage(ast.presentation,selector,request.page);
    if(slide.hidden && !readHidden) deny();
  }
  const modificationGate = createPptxModificationGate(initialAst.modifyVerifier);
  const assertEditable = (password?: string) => {
    if (!initialAst) throw new Error('PPTX session is closed');
    if (initialAst.identityConflicts?.length) throw new Error(initialAst.identityConflicts[0].message);
    return modificationGate(password);
  };
  let sourceEntries = initialEntries;
  let documentAst = freezePptxSnapshot(initialAst);
  const slideImportPreviews = new Map();
  const playbackSources = new Map();
  const authorFrames = createFrameProjection();
  const drawings = options.drawingClipboard ?? new PptxDrawingClipboard();
  const clipboard = options.slideClipboard ?? new PptxSlideClipboard();
  let branchIdentityAst: any;
  let history: Record<string, any>[] = [];
  let cursor = 0;
  let revision = 0;
  let cleanCursor = 0;
  let savedAst = documentAst, savedRevision = 0;
  const liveSignatureParts = () => documentAst.presentation.package.specialParts.signatures;
  let digitalSignatureParts = liveSignatureParts();
  const sourceSigned = digitalSignatureParts.length > 0;
  let savedSigned = sourceSigned;
  let encryptedSource = options.encryptedSource === true;
  const pageCache = createPptxPageCache(options.pageCacheBytes);
  const rules = localSlideRules(options.rules);
  const exports = createPptxExportQueue(pageCache, rules);
  const sessionId = 'pptx:' + randomBytes(16).toString('hex');
  const sourceDigest = sha256Hex(input);

  const snapshot = () => Object.freeze({ ast: documentAst, sourceEntries, revision });
  const restore = (value: Record<string, any>) => {
    lastPreflight.delete(documentAst);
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
  });
  const materializedEntries = () => materializePptxPresentationAst(documentAst, sourceEntries);
  let lastCompilation: any, lastDelivery: any;
  const serializePackage = (archiveMode = options.archiveMode ?? 'full') => {
    if (!documentAst) throw new Error('PPTX session is closed');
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
    const packageIdentity = pptxCopyIdentity(targetPath,documentAst.source.format);
    if (!packageIdentity) return;
    if (encryptedSource || sourceSigned || restricted || documentAst.identityConflicts?.length)
      throw new Error('受保护或有标识冲突的演示文稿不能直接更改副本类型。');
    if (!packageIdentity.format.endsWith('m') && documentAst.presentation.package.specialParts.macros.length)
      throw new Error('此文稿包含宏部件，请保留原格式。');
    const derived = freezePptxSnapshot({ ...documentAst, packageIdentity });
    return compilePptxArchive(derived,sourceEntries,initialEntries,{incrementalFrom:input}).bytes;
  };
  const receipts = new Map();
  // One successful preflight per session. Visibility toggles need no
  // allocated IDs or external inputs, so retain their frozen AST plan too.
  const lastPreflight = new WeakMap();
  const mutate = (command: PresentationEdit, { derived = false, dryRun = false, baseRevision, parentTransactionId, requestId, signal, replayClipboard, replayTrackIds, replayModificationIds, recovering = false, checkQuality = false }: { derived?: boolean; dryRun?: boolean; baseRevision?: number; parentTransactionId?: string; requestId?: string; signal?: AbortSignal; replayClipboard?: any; replayTrackIds?: readonly number[]; replayModificationIds?: readonly number[]; recovering?: boolean; checkQuality?: boolean } = {}) => {
    if (!documentAst) throw new Error('PPTX session is closed');
    assertEditable();
    const parent = history[cursor - 1]!;
    if (derived && (!parent || baseRevision === undefined || parentTransactionId !== parent.transactionId)) {
      throw new Error('PPTX derived edit requires the current parent transaction and base revision');
    }
    let fingerprint: any;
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
    const remember = (receipt: any) => {
      if (requestId !== undefined) {
        if (receipts.size >= 128) receipts.delete(receipts.keys().next().value);
        receipts.set(requestId, { fingerprint, receipt });
      }
      return receipt;
    };
    signal?.throwIfAborted();
    const previous = lastPreflight.get(documentAst);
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
    const captured = new Map();
    const resolveClipboard = ({ clipboardToken, kind, dataBase64 }: Record<string, any>) => {
      if (typeof clipboardToken !== 'string' || dataBase64 !== undefined) throw new TypeError('Invalid PPTX clipboard source');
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
    const candidate = prepared?.plan ?? applyPptxTransaction(working, command, {
      ...options, signal, derived, dryRun, resolveClipboard, recovering, allocateTableTrack: tracks.allocate,
      allocateModification: modifications.allocate,
    }, baseRevision);
    const trackIds = tracks.finish();
    const modificationIds = modifications.finish();
    signal?.throwIfAborted();
    const { result } = candidate;
    // Validation and edit planning must exactly match a commit. Stop before
    // publishing anything, including branch identity and retry bookkeeping.
    if (dryRun) {
      if (!checkQuality) {
        if (key && !trackIds.length && !modificationIds.length && !captured.size &&
            documentAst === before.ast && revision === before.revision) {
          // Publish only through the ordinary commit path below, including
          // cancellation, history, transaction IDs and revision advancement.
          const plan = key.startsWith('hidden/') && result.changed && candidate.sourceEntries === sourceEntries
            ? candidate : undefined;
          lastPreflight.set(documentAst, { key, revision, savedRevision, result, plan });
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
    lastPreflight.delete(documentAst);
    documentAst = candidate.ast;
    branchIdentityAst = undefined;
    revision += 1;
    digitalSignatureParts = liveSignatureParts();
    const transactionId = derived ? parent.transactionId : sessionId + '/' + revision;
    const operations = candidate.operations.map((op: any) => ({ ...op, transactionId, revision }));
    if (!derived) {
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
  // Resolve only once on the current AST. Never accept an external
  // descriptor or return an array backed by a document-owned buffer.
  const isolatedResource = (resource: Record<string, any>) => {
    const source = readPptxResourceBytes(documentAst, sourceEntries, resource.id);
    if (!source) throw new Error(`OOXML preview resource was not found: ${resource.id}`);
    const font = isPptxPreviewFontMime(resource.mimeType) ? readPptxEmbeddedFont(source) : undefined;
    return Object.freeze({ bytes: Buffer.from(font?.bytes ?? source), mimeType: resource.mimeType });
  };
  const preview = (previewOptions: Record<string, any> = {}) => {
    previewOptions.signal?.throwIfAborted();
    if (!documentAst) throw new Error('PPTX session is closed');
    // A reduced session exposes only slide-bounded projections. Whole-deck
    // projections and playback handles would otherwise disclose assets from
    // slides or speaker notes outside the granted scope.
    if ((!readHidden || !readNotes) && !['pptx-agent-ast','pptx-agent-page','pptx-agent-resource',
        'presentation-revision','presentation-print-page'].includes(previewOptions.view))
      throw new Error('当前授权范围不包含整稿投影或资源。');
    if (documentAst.identityConflicts?.length && ['shape-clipboard', 'slide-clipboard'].includes(previewOptions.view)) {
      throw new Error(documentAst.identityConflicts[0].message);
    }
    if (previewOptions.view==='presentation-frame-resize' || previewOptions.view==='presentation-frame-text') {
      assertEditable();
      const {command,signal}=previewOptions;
      if (previewOptions.view==='presentation-frame-resize'
          ? command?.kind!=='presentation.setShapeTransform' || !command.bounds
          : !['presentation.setShapeTextCharacters','presentation.setShapeText'].includes(command?.kind))
        throw new TypeError('请选择一个文字框。');
      const candidate=applyPptxTransaction(snapshot(),command,{...options,signal,dryRun:true},revision);
      const source={ast:candidate.ast,entries:candidate.sourceEntries,snapshot:sessionId+'@'+revision};
      const page=createFrameProjection()(source,candidate.ast.presentation,command,slideRenderOptions(previewOptions.target,rules))
        .slides.find((slide: Record<string, any>)=>slide.id===command.slideId);
      signal?.throwIfAborted();
      return {revision,frame:page?.textFrames?.[command.shapeId]};
    }
    if (previewOptions.view==='presentation-text-fit') {
      assertEditable();
      const {command,signal}=previewOptions;
      if (!['presentation.setShapeTextCharacters','presentation.setShapeText','presentation.replaceTextRange'].includes(command?.kind))
        throw new Error('请选择单个文本框的文字修改。');
      const before=snapshot();
      const projection=previewOptions.target===undefined ? undefined : slideRenderOptions(previewOptions.target,rules);
      const tryEdit=(edit: Record<string, any>)=>applyPptxTransaction(before,edit,{...options,signal,dryRun:true},revision);
      const draft=tryEdit(command);
      const measure=(candidate: Record<string, any>)=>candidateTextFit({ast:candidate.ast,entries:candidate.sourceEntries,
        snapshot:sessionId+'@'+revision},command,signal,projection);
      const proposed=draft.result.changed && measure(draft);
      if (!(proposed as typeof proposed & { resize: any })?.resize) return {revision,proposed};
      // Re-run from the committed snapshot, including all normal transform,
      // group, connection and lock checks. Neither candidate is published.
      const combined={kind:'document.batch',commands:[command,(proposed as typeof proposed & { resize: any }).resize]};
      const verified=measure(tryEdit(combined));
      signal?.throwIfAborted();
      if (!verified || verified.temporary || verified.clipped.length || verified.overflow.x || verified.overflow.y ||
          verified.lineCount!==(proposed as typeof proposed & { lineCount: number }).lineCount || verified.lines.some((line,i)=>line.end!==(proposed as typeof proposed & { lines: any }).lines[i]?.end) ||
          verified.fontIds.some((digest,i)=>digest!==(proposed as typeof proposed & { fontIds: any }).fontIds[i])) return {revision,proposed};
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
      const frozen = playbackSources.get(token);
      if (!frozen || frozen.snapshot !== requested) throw new Error('Expired presentation playback source');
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
      return { ...previewPptxShapeMerge(documentAst, previewOptions as Parameters<typeof previewPptxShapeMerge>[1]), revision };
    }
    if (previewOptions.view === 'presentation-theme-preview') {
      const { themePartPath, masterPartPath, component, pageId, designPartPath } = previewOptions;
      const command = { kind: 'presentation.setPresentationTheme', themePartPath,
        ...(masterPartPath !== undefined ? { masterPartPath } : {}),
        ...(component !== undefined ? { component } : {}) };
      const temporary = editPptxAstThemeDesign(documentAst, command, sourceEntries);
      previewOptions.signal?.throwIfAborted();
      const { presentation } = projectPptxPresentationAst({ ast: temporary.ast, filePath, revision });
      const page = designPartPath
        ? [...presentation.masters!, ...presentation.layouts!, ...presentation.notesMasters!, ...presentation.handoutMasters!]
          .find(part => part.partPath === designPartPath)
        : presentation.slides.find(slide => slide.id === pageId);
      if (!page) throw new Error('PPTX theme preview target was not found');
      const master = (page as typeof page & {master?: {partPath: string}}).master! && presentation.masters!.find(part => part.partPath === (page as typeof page & {master?: {partPath: string}}).master!.partPath);
      return { page, master, revision };
    }
    if (previewOptions.view === 'presentation-import-source') {
      const { sourceToken, resource, release } = previewOptions;
      // Keep the imported package as the baseline. Page the native AST comparison
      // against the same two snapshots, without re-importing or exposing restore commands.
      const review = (source: Record<string, any>, token: string) => compareVersions(comparisonSource(false),
        { ast: source.ast, entries: source.entries, origin: 'import', snapshot: 'import@' + token },
        { offset: previewOptions.offset, limit: 100,
          snapshot: previewOptions.snapshot, baselineSnapshot: previewOptions.baselineSnapshot },
        false, previewOptions.signal, (kind, field) => kind === 'extension' || kind === 'presentation' || kind === 'transform'
          || kind === 'inheritance' || kind === 'slide' || kind === 'shape-ambiguous' || kind === 'slide-ambiguous'
          || kind === 'resource-path' || kind === 'resource-content' || (kind === 'link' && field === 'pictureSources.vectorLink'));
      if (release === true) {
        slideImportPreviews.delete(sourceToken);
        return {};
      }
      if (typeof sourceToken === 'string') {
        const source = slideImportPreviews.get(sourceToken);
        if (!source) throw new Error('The PPTX import preview has expired.');
        if (previewOptions.reviewComparison === true) return { comparison: review(source, sourceToken) };
        const descriptor = pptxPreviewResource(source.ast, resource);
        const bytes = descriptor && readPptxResourceBytes(source.ast, source.entries, resource);
        if (!descriptor || !bytes) throw new Error('The PPTX import preview resource is unavailable.');
        return { mime: descriptor.mimeType, base64: Buffer.from(bytes).toString('base64') };
      }
      if (previewOptions.designFor !== undefined) {
        const active=documentAst.presentation.slides.find((s: Record<string, any>)=>s.id===previewOptions.designFor);
        if (!active) throw new Error('请选择要套用主题的幻灯片。');
        const transaction={ast:documentAst,sourceEntries,revision};
        const opts={ ...options,signal:previewOptions.signal,dryRun:true };
        const imported=applyPptxTransaction(transaction,{kind:'presentation.importSlides',theme:'source',
          mastersOnly:true,dataBase64:previewOptions.dataBase64},opts,revision);
        const deck=imported.ast.presentation;
        const masters=deck.masters.filter((m: Record<string, any>)=>!documentAst.presentation.masters.some((old: Record<string, any>)=>old.partPath===m.partPath));
        const master=masters[previewOptions.masterIndex??0];
        if(!master)throw new Error('未找到可用的来源母版。');
        const layouts=deck.layouts.filter((l: Record<string, any>)=>l.master?.partPath===master.partPath);
        if(!layouts.length)throw new Error('该母版没有可用的版式。');
        const targets=documentAst.presentation.slides.filter((s: Record<string, any>)=>previewOptions.scope==='all' ||
          (previewOptions.scope==='master'?s.master?.partPath===active.master?.partPath:s.id===active.id));
        const changes=[];
        for(const page of targets) {
          const old=deck.layouts.find((l: Record<string, any>)=>l.partPath===page.layout?.partPath);
          const layout=layouts.find((l: Record<string, any>)=>old?.name&&l.type===old.type&&l.name===old.name)
            ?? layouts.find((l: Record<string, any>)=>l.type===old?.type) ?? layouts.find((l: Record<string, any>)=>l.type==='blank') ?? layouts[0];
          if (!layout) throw new Error('该母版没有可用的版式。');
          changes.push({kind:'presentation.setSlideLayout',slideId:page.id,layoutPartPath:layout.partPath,resetColorMap:true});
          if(page.directBackground)changes.push({kind:'presentation.setSlideBackground',slideId:page.id,background:null});
          if(page.showMasterShapes===false)changes.push({kind:'presentation.setSlideMasterShapes',slideId:page.id,showMasterShapes:true});
        }
        const candidate=applyPptxTransaction({...imported,revision},{kind:'document.batch',commands:changes},opts,revision);
        const {presentation}=projectPptxPresentationAst({ast:candidate.ast,filePath,revision});
        const token=nextDocumentGuid();
        slideImportPreviews.set(token,{ast:candidate.ast,entries:candidate.sourceEntries});
        if(slideImportPreviews.size>3)slideImportPreviews.delete(slideImportPreviews.keys().next().value);
        return {sourceToken:token,page:presentation.slides.find(s=>s.id===active.id),revision,changes,
          count:targets.length,masters:masters.map((m: Record<string, any>)=>({name:m.name,theme:m.theme?.name}))};
      }
      const input = pptxSlideImportBytes(previewOptions.dataBase64);
      const { ast, entries } = parsePptxDocument(input, { limits:options.readLimits, signal:previewOptions.signal });
      const { presentation } = projectPptxPresentationAst({ ast, filePath: 'source.pptx' });
      const token = nextDocumentGuid();
      const comparison = previewOptions.reviewComparison === true ? review({ ast, entries }, token) : undefined;
      slideImportPreviews.set(token, { ast, entries });
      if (slideImportPreviews.size > 3) slideImportPreviews.delete(slideImportPreviews.keys().next().value);
      if (comparison) return { sourceToken: token, presentation, comparison, revision };
      const position = previewOptions.position ?? documentAst.presentation.slides.length;
      const mapping = pptxLayoutMatches(ast.presentation as Parameters<typeof pptxLayoutMatches>[0], documentAst.presentation, position);
      return { sourceToken: token, presentation, layoutMatches: ast.presentation.slides.map(s=>mapping.get(s.layout?.partPath as string)) };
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
      const expected = previewOptions.selector?.snapshot;
      if (previewOptions.selector?.offset > 0 && !expected) {
        throw new Error('PPTX 分页续读必须携带首次读取的快照 snapshot。');
      }
      if (expected !== undefined && expected !== snapshot) throw new Error('PPTX 快照版本已变更，请从第一页重新读取。');
      const { selector: requestedSelector = {}, signal } = previewOptions;
      const current = { ast: documentAst, entries: sourceEntries, snapshot };
      const saved = { ast: savedAst, entries: sourceEntries, snapshot: savedRevision === 0 ? 'source@' + sourceDigest : sessionId + '@' + savedRevision };
      if (!requestedSelector || typeof requestedSelector !== 'object' || Array.isArray(requestedSelector)) throw new TypeError('PPTX 选择器无效。');
      if (requestedSelector.scope!=='playback' && ['timeMs','history'].some(key=>Object.hasOwn(requestedSelector,key)))
        throw new TypeError('时刻和触发历史只能用于放映状态查询。');
      if (['fitProfile','omitMasterDecoration','renderTarget'].some(key=>Object.hasOwn(requestedSelector,key)))
        throw new TypeError('不能直接设置内部排版参数。');
      const selector = previewOptions.target === undefined ? requestedSelector :
        { ...requestedSelector, ...slideRenderOptions(previewOptions.target, rules) };
      if (selector.compareSaved === true && (selector.baselineSnapshot !== undefined || selector.offset > 0)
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
        const publish = (image: Record<string, any>) => {
          signal?.throwIfAborted();
          if (documentAst !== current.ast || revision !== requested || (selector.compareSaved && savedAst !== saved.ast)) {
            throw new Error('PPTX 快照版本已变更，请从第一页重新读取。');
          }
          const slide = current.ast.presentation.slides[image.metadata.page - 1];
          return { snapshot, revision: requested, ...image, metadata: { ...image.metadata, review: agentPageReview(slide, image.metadata) } };
        };
        if (previewOptions.deferred && signal) return pageCache.renderAsync(current, saved, selector, signal).then(publish);
        return publish(pageCache.render(current, saved, selector, signal));
      }
      if (selector.scope === 'plan') {
        if (previewOptions.savedSource) throw new Error('请在已打开的演示文稿上预检编辑方案。');
        const pptx = editPlan(documentAst.presentation, { ...selector, page: selector.page ?? previewOptions.page },
          (command, opts) => session.preflight(command, { ...opts, baseRevision: revision, signal }),
          target => (inspectPage(current, saved, { scope: 'layout', ...target }, undefined, signal) as { boxes: Record<string, any> }).boxes.items[0]);
        return { snapshot, revision, kind: 'pptx.ast-selection', pptx };
      }
      if (selector.scope === 'delivery') {
        // Never materialize parts or compile a package for an Agent read.
        // Only project explicit validation evidence for this AST revision.
        const format = lastDelivery?.summary.revision === revision ? lastDelivery : undefined;
        return { snapshot, revision, kind: 'pptx.ast-selection',
          pptx: deliveryReport(current, saved, { ...selector, page: selector.page ?? previewOptions.page }, signal, format, pageCache) };
      }
      if (selector.scope === 'comparison') {
        if (selector.against !== undefined) throw new Error('需要通过文档服务授权比较稿。');
        return compare({ ...selector, page: selector.page ?? previewOptions.page }, previewOptions.savedSource, undefined, signal);
      }
      if (selector.scope === 'layout' || selector.scope === 'region' && selector.detail === true) {
        return { snapshot, revision, kind: 'pptx.ast-selection', pptx: pageCache.inspect(current, saved, selector, previewOptions.page, signal) };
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
      return { ...inspectPptxTimingAst(slide, previewOptions), revision };
    }
    if (previewOptions.view === 'shape-clipboard') {
      if (!documentAst) throw new Error('PPTX session is closed');
      const { native, purpose = 'copy', slideId, shapeIds } = previewOptions;
      if (native && purpose !== 'copy' && (!['animation', 'format'].includes(purpose) || shapeIds?.length !== 1)) {
        throw new TypeError('PPTX painting requires one source object and a valid brush');
      }
      const parts = documentAst === initialAst ? sourceEntries : pptxClipboardParts(documentAst, sourceEntries, [slideId]);
      if (!native) return capturePptxShapes(parts, documentAst, previewOptions);
      const capture = capturePptxShapes(parts, documentAst, {
        ...previewOptions, includeTiming: purpose === 'copy' ? previewOptions.includeTiming : purpose === 'animation',
      });
      if (!('fragment' in capture)) throw new Error('Missing native PPTX drawing fragment');
      const { fragment, ...summary } = capture;
      return { ...summary, token: drawings.capture(sessionId, purpose, fragment) };
    }
    if (previewOptions.view === 'slide-clipboard') {
      const { token, slideIds, sameDocument } = previewOptions;
      if (!documentAst) throw new Error('PPTX session is closed');
      if (token !== undefined) return clipboard.read(token, sessionId, sameDocument === true, previewOptions.native === true);
      const available = new Set(documentAst.presentation.slides.map((slide: Record<string, any>) => slide.id));
      if (!Array.isArray(slideIds) || !slideIds.length || new Set(slideIds).size !== slideIds.length
          || !slideIds.every(id => available.has(id))) throw new TypeError('请选择有效的幻灯片。');
      const ids = [...slideIds];
      const ast = documentAst;
      const entries = sourceEntries;
      const key = clipboard.capture(sessionId, (local, native) => {
        if (local && ast === documentAst) return { duplicateIds: ids, revision };
        // Only the fragment, never the original package, can leave the session.
        const parts = ast === initialAst ? entries : pptxClipboardParts(ast, entries, ids);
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
    if (previewOptions.view === 'svg-paint') return previewPptxSvgPaint(documentAst, sourceEntries, previewOptions as Parameters<typeof previewPptxSvgPaint>[2]);
    if (previewOptions.view === 'presentation-save-copy' && typeof previewOptions.publish === 'function') {
      const converted = convertedCopy(previewOptions.targetPath);
      if (converted) previewOptions.publish(converted);
      return { converted: !!converted };
    }
    if (previewOptions.view==='presentation-handoff') {
      if(!/\.pptx$/iu.test(filePath)||encryptedSource||sourceSigned||restricted){
        throw new Error('仅支持有完整读取权限的未签名、未加密 PPTX。');
      }
      return previewPresentationHandoff(documentAst, serializePackage, previewOptions.publish);
    }
    if (previewOptions.view === 'presentation-assembly' && typeof previewOptions.publish === 'function') {
      if (!/\.pptx$/iu.test(filePath) || encryptedSource || sourceSigned || restricted) {
        throw new Error('拆分与合并仅支持有完整读取权限的未签名、未加密 PPTX。');
      }
      assertEditable();
      const result = previewOptions.pictures ? picturePresentation(documentAst,previewOptions.pages,previewOptions.pictures,previewOptions.signal)
        : previewOptions.groups ? assemblePresentation(previewOptions.groups,previewOptions.signal)
        : selectPresentationPages(documentAst,sourceEntries,previewOptions.pages,documentAst===initialAst);
      previewOptions.signal?.throwIfAborted();
      previewOptions.publish(result);
      return { revision };
    }
    if (previewOptions.view === 'presentation-compression') {
      if (!/\.pptx$/iu.test(filePath) || encryptedSource || sourceSigned || restricted) {
        throw new Error('仅支持有完整读取权限的未签名、未加密 PPTX。');
      }
      assertEditable();
      const compile = (candidate: Record<string, any>) => compilePptxArchive(candidate.ast, candidate.sourceEntries, initialEntries,
        options.archiveMode === 'incremental' ? { incrementalFrom: input } : {}).bytes;
      const draft = snapshot();
      const baseline = documentAst === initialAst && sourceEntries === initialEntries ? input : compile(draft);
      const { bytes, commands, ...summary } = compressPresentation(draft,previewOptions.settings,baseline,compile,previewOptions.signal);
      previewOptions.signal?.throwIfAborted();
      if (!previewOptions.output) return { ...summary, revision };
      if (summary.state !== 'ready' || previewOptions.confirmation !== summary.confirmation) {
        throw new Error('文稿或压缩设置已变化，请重新试算。');
      }
      if (previewOptions.output === 'apply') return { revision, commands };
      if (previewOptions.output !== 'copy') throw new TypeError('Unknown compression output');
      return { revision, base64:Buffer.from(bytes).toString('base64'),
        name:filePath.split(/[\\/]/u).pop()!.replace(/\.pptx$/iu,'-压缩副本.pptx') };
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
      return { name: filePath.split(/[\\/]/u).pop()!.replace(/\.pptx$/iu, '-交付副本.pptx'),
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
      const publish = (image: Record<string, any>) => {
        if (!documentAst || sessionId + '@' + revision !== version) throw new Error('打印快照已变化，请重新打开打印预览。');
        const { metadata } = image;
        if (metadata.incomplete) throw new Error('页面资源不完整，无法生成打印画面。' + metadata.limitations.slice(0, 8).join('、'));
        return { revision, snapshot: version, slideId, layoutHash: metadata.layoutHash, sha256: metadata.sha256,
          limitations: metadata.limitations, base64: Buffer.from(image.bytes).toString('base64') };
      };
      if (previewOptions.deferred) {
        let result: any;
        return session.exportPages({ snapshot: version, slideIds: [slideId], width: pixels, signal: previewOptions.signal, target: previewOptions.target },
          (page: any) => { result = page }).then(() => publish(result));
      }
      return publish(pageCache.render(source, source, { slideId, output: 'print', width: pixels, ...slideRenderOptions(previewOptions.target, rules) }, previewOptions.signal));
    }
    if (previewOptions.view === 'presentation-export-pictures') {
      return { ...exportPptxPictureSelection(documentAst, sourceEntries, previewOptions as Parameters<typeof exportPptxPictureSelection>[2]), revision };
    }
    if (previewOptions.view === 'presentation-attachment') {
      const slide = documentAst.presentation.slides.find(({ id }: { id: string }) => id === previewOptions.slideId);
      const embedded = embeddedSlideObject(slide?.directElements ?? slide?.elements, previewOptions.shapeId);
      const part = embedded?.kind === 'embedded' && embedded.sourcePartPath;
      const source = part && readPptxResourceBytes(documentAst, sourceEntries, part);
      const bytes = source && compileWorkbook(source, documentAst.embeddedWorkbookEdits?.[part]);
      if (!bytes) throw new Error('The selected embedded attachment is unavailable.');
      const file = embedded.programId === 'Package' ? readOfficeFileAttachment(bytes) : undefined;
      return { name: file?.name ?? part.split('/').at(-1), base64: Buffer.from(file?.bytes ?? bytes).toString('base64') };
    }
    if (previewOptions.view === 'presentation-dependencies' || previewOptions.view === 'presentation-dependency-bundle') {
      return previewPptxDependencies(documentAst,sourceEntries,filePath,previewOptions);
    }
    const verifier = documentAst.modifyVerifier?.kind;
    const projected=projectPptxPresentationAst({ ast: documentAst, filePath, revision, resourceUrlBuilder: previewOptions.resourceUrlBuilder });
    const presentation=previewOptions.authorFrames ? authorFrames({ast:documentAst,entries:sourceEntries,
      snapshot:sessionId+'@'+revision},projected.presentation,undefined,slideRenderOptions(previewOptions.target,rules)) : projected.presentation;
    return { ...projected, presentation,
      ...(verifier === 'hash' || verifier === 'unsupported' ? { modificationProtection: verifier } : {}),
      snapshot: sessionId + '@' + revision };
  };
  // The private token retains the frozen root while an ordinary write is
  // in flight. An intervening edit or undo cannot acknowledge a newer root.
  const pendingOutputs=new WeakMap();
  const outputReceipt=()=>{
    const token=Object.freeze({revision});
    pendingOutputs.set(token,{ast:documentAst,cursor,revision});
    return token;
  };
  const markSaved = (ast: PresentationSnapshot, position: number, version: number) => {
    lastPreflight.delete(documentAst);
    savedAst = ast;
    savedRevision = version;
    cleanCursor = (position===0 ? initialAst : history[position-1]?.after.ast)===savedAst ? position : -1;
    savedSigned = savedAst.presentation.package.specialParts.signatures.length > 0;
  };
  const restoreCleanCursor = () => {
    if (!documentAst) throw new Error('PPTX session is closed');
    markSaved(documentAst,cursor,revision);
  };
  const acceptSaved = (receipt: any) => {
    if (!documentAst) throw new Error('PPTX session is closed');
    const pending=pendingOutputs.get(receipt);
    if (!pending) throw new Error('PPTX saved revision is stale');
    pendingOutputs.delete(receipt);
    markSaved(pending.ast,pending.cursor,pending.revision);
  };

  const comparisonSource = (savedSource: boolean) => {
    if (!documentAst) throw new Error('PPTX session is closed');
    return { ast: documentAst, entries: sourceEntries, sourceDigest, initialSlides: initialAst.presentation.slides, revision, readComments, restricted, origin: savedSource ? 'path' : 'id',
      snapshot: savedSource && revision === 0 ? 'source@' + sourceDigest : sessionId + '@' + revision };
  };
  const compare = (selector: Record<string, any>, savedSource: boolean, other: Record<string, any> | undefined, signal: AbortSignal) => {
    signal?.throwIfAborted();
    if (!readHidden || !readNotes) throw new Error('当前授权范围不包含整稿比较。');
    const live = comparisonSource(savedSource);
    const base = other ? comparisonSources.get(other)?.(selector.against.path !== undefined) : {
      ast: savedAst, entries: sourceEntries, origin: 'saved', snapshot: savedRevision ? sessionId + '@' + savedRevision : 'source@' + sourceDigest,
    };
    if (base?.restricted && !other?.canComparePresentation?.()) throw new Error('对照稿禁止整稿比较。');
    if (!base) throw new Error('无法读取另一份演示文稿的快照。');
    const pptx = compareVersions(live, base, selector, !other || other === session || base.sourceDigest === sourceDigest && (!revision || base.revision === 0), signal);
    for (const item of pptx.differences.items as readonly Record<string, any>[]) {
      if (!item.restore) continue;
      if (savedSource) { delete item.restore; continue }
      try {
        const receipt = session.preflight(item.restore.command, { baseRevision: revision, signal });
        item.restore = { ...item.restore, baseRevision: revision, changedNodeIds: receipt.changedNodeIds, validated: true };
      } catch (error) {
        signal?.throwIfAborted();
        delete item.restore;
        item.conflict = (error as Error).message;
      }
    }
    return { kind: 'pptx.ast-selection', revision, snapshot: live.snapshot, pptx };
  };
  // Pin the expected source *before* an asynchronous provider runs. A
  // cached reply from another session (even at the same revision), a saved
  // path response, or a missing provenance marker cannot pass as a live read.
  function projectionGuard(request: Record<string, any>) {
    if (typeof request.view !== 'string' || !request.view.startsWith('pptx-agent-')) return;
    const { snapshot, revision: requestedRevision } = comparisonSource(request.savedSource === true);
    const scope = request.selector?.scope ?? defaultPptxAgentScope(request.selector,request.page);
    const ast = request.view === 'pptx-agent-ast';
    const page = request.view === 'pptx-agent-page';
    const image = request.view === 'pptx-agent-resource';
    const target = page ? selectSlideByIdOrPage(documentAst.presentation,request.selector ?? {},request.page) : undefined;
    const size = page ? pptxPagePixels(documentAst.presentation.slideSize,request.selector ?? {}) : undefined;
    const resourceId = request.resource;
    return (result: Record<string, any>) => {
      if (documentAst && revision !== requestedRevision) {
        throw Object.assign(new Error('PPTX 读取结果与请求的 AST 快照或范围不符，请重新读取。'),
          { code:'pptx-stale-projection' });
      }
      if (!documentAst || result?.snapshot !== snapshot || result.revision !== requestedRevision ||
          ast && (result.kind !== 'pptx.ast-selection' || result.pptx?.scope !== scope) ||
          image && (result.resourceId !== resourceId || !result.mimeType?.startsWith('image/')) ||
          page && (result.metadata?.slideId !== target!.slide.id || result.metadata.page !== target!.position+1 ||
            result.metadata.width !== size!.width || result.metadata.height !== size!.height || result.mimeType !== 'image/png')) {
        throw new Error('PPTX 读取结果与请求的 AST 快照或范围不符，请重新读取。');
      }
    };
  }
  const session = {
    state,
    compare,
    projectionGuard,
    canComparePresentation: () => readHidden && readNotes,
    compatibility(request: Record<string, any>,canvas: any) {
      let writable=true;
      try { assertEditable() } catch { writable=false }
      return reviewPresentation({draft:snapshot(),version:sessionId+'@'+revision,rules,canvas,restricted,hidden:readHidden,writable,
      },request as Parameters<typeof reviewPresentation>[1]);
    },
    checkSave(operation: string) {
      // An unchanged copy retains the complete source package and its edit policy.
      // No edit grant is issued. The recipient must authenticate independently.
      if (operation === 'original-copy' && documentAst === initialAst) return;
      assertEditable();
      if(documentAst!==initialAst && digitalSignatureParts.length)
        throw new Error('签名演示文稿需要先明确移除数字签名。');
    },
    lastCompilation: () => lastCompilation,
    pageCacheStats: pageCache.stats,
    activeExports: exports.size,
    async exportPages(request: Record<string, any>, write: any) {
      if (!documentAst) throw new Error('PPTX session is closed');
      const source = { ast: documentAst, entries: sourceEntries, snapshot: sessionId + '@' + revision };
      if(!readHidden && Array.isArray(request.slideIds)) for(const slideId of request.slideIds)
        checkAgentScope(documentAst,{view:'pptx-agent-page',selector:{slideId}});
      return exports.stream(source, revision, request as Parameters<typeof exports.stream>[2], write);
    },
    retainedState: () => ({ history:history.length, receipts:receipts.size, pages:pageCache.stats().count,
      parts:sourceEntries.size, inputBytes:input?.byteLength ?? 0, imports:slideImportPreviews.size }),
    clearPageCache({ fonts = false } = {}) {
      pageCache.clear();
      if (fonts) resetPptxFontIndex();
    },
    assertEditable,
    ast: () => documentAst,
    preflight: (command: PresentationEdit, { baseRevision = revision, signal, checkQuality }: { baseRevision?: number; signal?: AbortSignal; checkQuality?: boolean } = {}) =>
      mutate(command, { dryRun: true, baseRevision, signal, checkQuality }),
    apply: (command: PresentationEdit, { baseRevision, requestId, signal }: { baseRevision?: number; requestId?: string; signal?: AbortSignal } = {}) => mutate(command, { baseRevision, requestId, signal }),
    replay(record: Record<string, any>) {
      if (!['pptx.internal.branch', 'pptx.internal.clipboard'].includes(record.kind)) return mutate(record as PresentationEdit, { recovering: true });
      const { retiredIdentities, command } = record;
      const replayClipboard = record.kind === 'pptx.internal.clipboard' ? new Map(record.snapshots) : undefined;
      const previous = branchIdentityAst;
      if (retiredIdentities) branchIdentityAst = retainPptxNodeIdentities({ ...documentAst, retiredIdentities }, documentAst);
      try { return mutate(command, { baseRevision: revision, replayClipboard, replayTrackIds: record.trackIds,
        replayModificationIds: record.modificationIds, recovering: true }); }
      catch (error) { branchIdentityAst = previous; throw error; }
    },
    applyDerived: (command: PresentationEdit, { baseRevision, parentTransactionId, signal }: { baseRevision?: number; parentTransactionId?: string; signal?: AbortSignal } = {}) =>
      mutate(command, { derived: true, baseRevision, parentTransactionId, signal }),
    undo() {
      if (cursor === 0) return false;
      assertEditable();
      restore(history[cursor - 1]!.before);
      cursor -= 1;
      revision += 1;
      return true;
    },
    redo() {
      if (cursor >= history.length) return false;
      assertEditable();
      restore(history[cursor]!.after);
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
    serializeEncrypted(encryptionOptions: Record<string, any> = {}) {
      return encryptOfficeOpenXmlPackage(serializePackage(), {
        ...encryptionOptions, packIri: true,
        cryptography: encryptionOptions.cryptography ?? options.cryptography ?? officeCryptography,
        entropy: encryptionOptions.entropy ?? options.entropy ?? officeEntropy,
      });
    },
    saveEncrypted(encryptionOptions: Record<string, any> = {}) {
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
    inspectPackage(request: Record<string, any>, signal: AbortSignal) {
      signal?.throwIfAborted();
      if (request.section === 'change-targets' || request.section === 'legacy-comment-targets') {
        return { ...inspectPptxChangeTargets(documentAst, request, signal), revision, outputSnapshot: sessionId + '@' + revision };
      }
      const report = { ...inspectPptxSourceEntries(materializedEntries(), filePath, sourcePhysicalEntries, request, signal,
        initialAst.presentation.slides[0]?.id !== documentAst.presentation.slides[0]?.id),
        revision, outputSnapshot: sessionId + '@' + revision, basis: 'compiled-parts' };
      if (report.section !== 'signatures') return report;
      const signatureState = digitalSignatureParts.length ? 'present' : !sourceSigned ? 'unsigned'
        : savedSigned ? 'removal-pending' : 'removed';
      return { ...report, signatureState };
    },
    async validateSchema(request: Record<string, unknown>, signal: AbortSignal) {
      signal?.throwIfAborted();
      const snapshotRevision = revision;
      const purpose = request.purpose ?? 'working';
      if (!['source', 'working', 'delivery'].includes(purpose as string)) throw new Error('未知的演示文稿验证范围。');
      const artifact = purpose === 'delivery' ? serializePackage(request.archiveMode) : undefined;
      const archiveMode = artifact && lastCompilation.archiveMode;
      const slides = documentAst.presentation.slides;
      const operations = artifact && history.slice(0, cursor).flatMap(item => item.operations);
      const entries = artifact ?? (purpose === 'source' ? initialEntries : materializedEntries());
      const result = await validatePptxSchema(entries, request, signal, initialEntries);
      signal?.throwIfAborted();
      const version = { revision: snapshotRevision, outputSnapshot: sessionId + '@' + snapshotRevision };
      if (!artifact) return { ...result, ...version, basis: purpose === 'source' ? 'opened-package' : 'compiled-parts' };
      const sha256 = sha256Hex(artifact);
      const delivery = projectPptxDeliveryFormat(result as typeof result & Parameters<typeof projectPptxDeliveryFormat>[0], slides, operations!, { ...version, sourceHash: sourceDigest, sha256, archiveMode });
      if (documentAst && revision === snapshotRevision) lastDelivery = delivery;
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
      const resource = pptxPreviewResource(documentAst, resourceId);
      if (resource) return isolatedResource(resource);
      if (!resourceId || normalizePartPath(resourceId) !== resourceId) {
        throw new Error(`Invalid OOXML preview resource path: ${resourceId}`);
      }
      throw new Error(`OOXML preview resource was not found: ${resourceId}`);
    },
    entries: () => new Map([...materializedEntries()].map(([path, bytes]) => [path, Buffer.from(bytes)])),
    close() {
      exports.close();
      comparisonSources.delete(session);
      receipts.clear();
      lastPreflight.delete(documentAst);
      pageCache.clear();
      slideImportPreviews.clear();
      playbackSources.clear();
      drawings.detach(sessionId, !!options.drawingClipboard);
      clipboard.detach(sessionId, !!options.slideClipboard);
      lastCompilation = undefined;
      savedAst = undefined;
      input = undefined!;
      initialAst = undefined;
      initialEntries = undefined;
      sourcePhysicalEntries = undefined;
      sourceEntries = new Map();
      documentAst = undefined;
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

export async function createPptxDocumentSessionWithPassword(filePath: string, input: Uint8Array, options: Record<string, any> = {}) {
  const { password, maxDecryptedBytes, maxEncryptedBytes, maxSpinCount, cryptography = officeCryptography, ...rest } = options;
  const decrypted = await decryptOfficeOpenXmlPackage(input, {
    password, packIri: true,
    cryptography,
    ...(maxDecryptedBytes === undefined ? {} : { maxDecryptedBytes }),
    ...(maxEncryptedBytes === undefined ? {} : { maxEncryptedBytes }),
    ...(maxSpinCount === undefined ? {} : { maxSpinCount }),
  });
  return openPptxDocumentSession(filePath, decrypted, { ...rest, cryptography, encryptedSource: true });
}
