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
import { omitUndefined, optionalField, isList } from '@mokrew/contracts/field-values';
import type { WordConformance, WordSourceAttributes } from '@mokrew/contracts/word-conformance';
import type { WordPageSlice } from './wordCommandInputs.js';
import type { WordCommand, WordDocumentEditCommand, WordSessionSnapshot } from './wordTypes.js';
import type { OoxmlEntrySource } from '@mokrew/document/opc/ooxml/index';
import { assertTextMarkup } from './ast/textPreservation.js';
import { readOfficeFileAttachment } from '@mokrew/document/opc/ooxml/embeddedFile';
import { createBlankDocxAst } from '../../blank.js';
import { checkDocxReference, resolveDocxReferences } from '@mokrew/contracts/docx-reference';
import { consolidateDocxDefaults } from './compatibility/contentDefaults.js';
import { compileBindingChanges } from './compiler/binding.js';
import { inspectionScope, cleanInspectionParts, checkInspectionCopy } from './editor/inspectionCopy.js';
import { closedDocxView, docxPaginationVersion, retireDocxLayouts } from './ast/layout.js';
import { readDocxAgentOverview, readDocxAgentView } from './ast/agentView.js';
import { checkTextTarget, textPositionChanges } from './ast/textPositions.js';
import { docxFailure } from './failure.js';
import { docxRead, docxStage } from './diagnostics.js';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { planWordFragment } from '@mokrew/docx-shared/clipboard-paste';
import { nextDocumentParagraphId, withWordIdentifiers } from './editor/native/wordIdentifiers.js';
import { documentFormat } from '@mokrew/contracts/file-format';
import { createCipheriv, createDecipheriv, createHash, createHmac, randomBytes, randomUUID, timingSafeEqual } from 'node:crypto';
import { type OoxmlCompressedPart, createOoxmlPartLookup, copyOoxmlArchiveInput, writeOoxmlArchive } from '@mokrew/document/opc/opc/package';
import { extname } from 'node:path';
import { decryptOfficeOpenXmlPackage, encryptOfficeOpenXmlPackage, inspectOfficeCompoundContainer } from '@mokrew/document/opc/ooxml/encryption';
import { normalizePartPath } from '@mokrew/document/opc/projection/pathUtils';
import { parseDocxDocumentAst } from './parser/document.js';
import { projectDocxDocumentAst } from './render/projection.js';
import { type DocxPlannedChange, prepareDocxCommand } from './editor/commands.js';
import { compileDocxArchive, compileDocxPackageEntries, compileDocxWorkbook } from './compiler/package.js';
import { projectWordReviewNodes } from './editor/native/wordDocumentEditor.js';
import { joinsTyping, typingRun, type TypingRun } from './editor/typing.js';
import { editInlineParagraph, inlineParagraphProjection } from './editor/inlineTransaction.js';
import { editDocxParts, supportsDocxPartEdit } from './editor/transaction.js';
import { DocxPartStore } from './opc/partStore.js';
import { readDocxArchive } from './opc/archiveLimits.js';
import { docxArchiveView } from './opc/archiveView.js';
import { saveTimeProperty } from './opc/coreProperties.js';
import { readDocxXmlPart } from './parser/xmlPart.js';
import { createDocxXmlPartDraft } from './ast/xmlPart.js';
import { bindDerivedPlan } from './editor/derivedPlan.js';
import { type WordMailMergeExportRequest, exportWordMailMerge } from './wordMailMergeOutput.js';
import { type WordMailMergeOptions, projectWordMailMergeRecord } from './wordMailMergeRuntime.js';
import { readWordFontPart } from './parser/wordFontPart.js';
import { readWordPackage } from './parser/wordPackage.js';
import { inspectWordSourceAttributes, wordSourceParts } from './wordSourceAttributes.js';
import { type WordReferenceSource, readWordReferencedDocument } from './editor/wordLinkedEdits.js';
import { assertWordReadOnlyRangeEdit } from './wordPermissionRanges.js';

type EncryptionOptions = NonNullable<Parameters<typeof encryptOfficeOpenXmlPackage>[1]>;
type DocxSessionOptions = EncryptionOptions & {
  clock?: { now(): Date };
  signal?: AbortSignal;
  archiveLimits?: Parameters<typeof readDocxArchive>[1];
  maxUndoEntries?: number;
  maxUndoResourceBytes?: number;
  recoveryBaseIsDirty?: boolean;
  encryptedSource?: boolean;
  encryptedDigest?: string;
  sourceByteLength?: number;
};
type DocxEditContext = {
  signal?: AbortSignal;
  sessionId?: string;
  expectedRevision?: number;
  requestId?: string;
  viewId?: string;
  typingGroup?: string;
  mergeTyping?: boolean;
  wordParagraphUpdate?: boolean;
  typingCount?: number;
};
type DocxChange = Partial<Pick<DocxPlannedChange, 'changedNodeIds' | 'structuralChanges' | 'diagnostics' | 'inverse'>> & {
  changed: boolean;
  changedParts: readonly string[];
  positionChanges?: ReturnType<typeof textPositionChanges>;
};
type DocxSnapshot = Readonly<{ ast: WordSessionSnapshot; sourceEntries: Map<string, Uint8Array> }>;
type DocxDraft = DocxSnapshot & { result: DocxChange };
type DocxTransaction = { working: DocxSnapshot; result: DocxChange };
type DocxSaveToken = Readonly<{ stateId: number; byteLength: number; sequence: number }>;
type DocxPublisher = (bytes: Uint8Array) => void;
type ResourceUrlBuilder = Parameters<typeof projectDocxDocumentAst>[2];
type DocxCompressionRequest = {
  whole: boolean;
  discard: boolean;
  pictures: Pick<WordCommand<'word.replaceImage'>, 'drawingId'|'base64'|'mimeType'>[];
  publish?: DocxPublisher;
};
type DocxPageRequest = {
  range?: WordPageSlice;
  additional: readonly { bytes: Buffer; name: string }[];
  publish: DocxPublisher;
};

const officeCryptography = { createCipheriv, createDecipheriv, createHash, createHmac, timingSafeEqual };
const officeEntropy = { bytes: randomBytes };

export function createDocxDocumentSession(filePath: string, input: Uint8Array, options: DocxSessionOptions = {}) {
  if (documentFormat(filePath) !== 'docx') throw new Error('Word document session requires a Word document extension');
  const {signal, ...settings} = options;
  signal?.throwIfAborted();
  const { entries, compressed, bytes } = readSource(input, {...optionalField('signal', signal), archiveLimits:settings.archiveLimits});
  signal?.throwIfAborted();
  let ast: ReturnType<typeof parseDocxDocumentAst>;
  try { ast = parseDocxDocumentAst(entries, filePath, { ...optionalField('signal', signal) }) }
  catch (error) {
    signal?.throwIfAborted();
    throw openFailure(error, 'parse');
  }
  signal?.throwIfAborted();
  return sessionFromAst(filePath, ast, entries, compressed, bytes, settings);
}

function openFailure(error: unknown, stage: 'parse' | 'archive') {
  const detail = String(error && typeof error === 'object' && 'message' in error ? error.message ?? error : error);
  const code = /limit exceeded/u.test(detail) ? 'docx-resource-limit'
    : stage === 'archive' ? 'docx-invalid-archive' : 'docx-invalid-document';
  // Preserve a more specific OPC failure (including its byte offset). Clients
  // can use the broader category to decide whether recovery is appropriate.
  if (error instanceof Error && 'code' in error && typeof error.code === 'string') {
    return Object.assign(error,{category:code,stage});
  }
  return Object.assign(new Error(detail,{cause:error}), {code,category:code,stage});
}

function readSource(input: Uint8Array, {signal, archiveLimits}: Pick<DocxSessionOptions, 'signal' | 'archiveLimits'> = {}) {
  docxStage('parse-input');
  signal?.throwIfAborted();
  const compressed = new Map<string, OoxmlCompressedPart>();
  try {
    // The ZIP reader can return views of its input for compressed payloads.
    // Pin a private buffer after checking the budget, before parsing entries.
    const bytes = copyOoxmlArchiveInput(input, archiveLimits);
    const entries = readDocxArchive(bytes, archiveLimits, signal, (part, record) => compressed.set(part, record));
    return { entries, compressed, bytes };
  } catch (error) {
    signal?.throwIfAborted();
    throw openFailure(error,'archive');
  }
}

// Start an unsaved document without manufacturing a backing ZIP. Templates
// retain all their parts and relationships. Only the main content type changes.
export function createDocxDraftSession(filePath = 'Untitled.docx', template?: Uint8Array, options: DocxSessionOptions = {}) {
  if (extname(filePath).toLowerCase() !== '.docx') throw new Error('A new DOCX draft needs a .docx destination');
  if (template === undefined) return sessionFromAst(filePath, createBlankDocxAst(), new Map<string, Uint8Array>(), new Map<string, OoxmlCompressedPart>(), undefined, options);
  const { entries, compressed } = readSource(template, options);
  const input = parseDocxDocumentAst(entries, 'Template.dotx');
  if (input.container.identity !== 'template' || input.container.signatureInspection.signatures.length)
    throw new Error('A DOCX draft requires an unsigned, macro-free DOTX template');
  const ast=wordContainerAst(input,entries,filePath,'document');
  return sessionFromAst(filePath, ast, entries, compressed, undefined, options);
}

function wordContainerAst(input:WordSessionSnapshot,entries: OoxmlEntrySource,filePath: string,identity:'document'|'template'){
  const part = input.xmlParts.find(part => part.path === '[Content_Types].xml');
  if (!part) throw new Error('Missing DOCX content types');
  const draft = createDocxXmlPartDraft(part);
  const root = draft.tree.children.find(node => node.kind === 'element');
  const path = '/' + input.mainPart.path;
  const item = root?.children.find(node => node.kind === 'element' && node.name.localName === 'Override'
    && node.attributes.some(attr => attr.name.localName === 'PartName' && attr.value === path));
  const type = item?.kind==='element' ? item.attributes.find(attr => attr.name.localName === 'ContentType') : undefined;
  if (!type || type.value !== input.container.contentType) throw new Error('Cannot locate Word main part declaration');
  type.value = 'application/vnd.openxmlformats-officedocument.wordprocessingml.'+identity+'.main+xml';
  const parts = input.xmlParts.map(value => value === part ? draft.commit() : value);
  const ast = parseDocxDocumentAst(entries, filePath, { xmlParts: parts, source: input });
  if (ast.container.identity !== identity) throw new Error('Invalid Word package content type');
  return ast;
}

function sessionFromAst(filePath: string, initialAst: WordSessionSnapshot, sourceEntries: Map<string, Uint8Array>, compressed: Map<string, OoxmlCompressedPart>, originalBytes: Buffer<ArrayBuffer> | undefined, options: DocxSessionOptions) {
  let originals: Parameters<typeof compileDocxArchive>[3] = { entries: sourceEntries, compressed };
  let originalAst: WordSessionSnapshot | undefined = initialAst;
  let documentAst: WordSessionSnapshot | undefined = initialAst;
  const reviewProjections = new WeakMap<WordSessionSnapshot,Map<string,WordSessionSnapshot>>();
  const lifetime = new AbortController();
  const childEditors=new Set<()=>void>();
  let plans = new WeakMap<object, DocxTransaction & { operation: WordDocumentEditCommand }>();
  const layoutRequests=new Map<string,AbortController>();
  const layoutCounts={started:0,projected:0,published:0,cancelled:0};
  const yieldLayout=()=>new Promise<void>(resolve=>setImmediate(resolve));
  function activeSignal(signal: AbortSignal | undefined) {
    requireOpen();
    return signal ? AbortSignal.any([lifetime.signal,signal]) : lifetime.signal;
  }
  const sourceAttributes = inspectWordSourceAttributes();
  let history: Readonly<{ before: DocxSnapshot; after: DocxSnapshot }>[] = [];
  let cursor = 0;
  // The host keeps the recovery journal, while only this suffix owns
  // additional live snapshots. A branched redo tail is not an eviction.
  let discarded = 0;
  const discardPrefix = (count: number) => {
    history.splice(0,count);
    cursor -= count;
    discarded += count;
  };
  const budget = (value: number | undefined,name: string) => {
    if (value === undefined) return Infinity;
    if (!Number.isSafeInteger(value) || value < 0) throw new RangeError('Invalid DOCX ' + name);
    return value;
  };
  const maxEntries = budget(options.maxUndoEntries,'maxUndoEntries');
  const maxResourceBytes = budget(options.maxUndoResourceBytes,'maxUndoResourceBytes');
  function historyUsage(trim = false) {
    const pinned = new Set<Uint8Array>();
    const retained = new Set<Uint8Array>();
    const blobs = (entries: OoxmlEntrySource,add: (bytes: Uint8Array) => void) => {
      for (const [name,bytes] of entries) if (/^(?:.*\/)?(?:media|fonts|embeddings)\//iu.test(name)) add(bytes);
    };
    if (originals) blobs(originals.entries,bytes=>pinned.add(bytes));
    blobs(sourceEntries,bytes=>pinned.add(bytes));
    let retainedBytes = 0;
    // A snapshot shared with the current or original package costs no
    // additional media. Count the remaining buffers only once per identity.
    const include = (bytes: Uint8Array) => {
      if (!pinned.has(bytes) && !retained.has(bytes)) {
        retained.add(bytes);
        retainedBytes += bytes.byteLength;
      }
    };
    for (let i=history.length-1;i>=0;i--) {
      const entry = history[i];
      if (!entry) continue;
      blobs(entry.after.sourceEntries,include);
      blobs(entry.before.sourceEntries,include);
      if (trim && (retainedBytes>maxResourceBytes || history.length-i>maxEntries)) {
        discardPrefix(i+1);
        break;
      }
    }
    if (!trim) return Object.freeze({undo:cursor,redo:history.length-cursor,
      retainedResources:retained.size,retainedBytes,maxEntries,maxResourceBytes});
    return undefined;
  }
  // Published versions never rewind. History navigation restores the exact immutable
  // state, so a new branch at the same depth cannot inherit an old save point.
  let revision = 0;
  const stateIds = new WeakMap([[documentAst, 0]]);
  function stateIdOf(ast: WordSessionSnapshot) {
    const id = stateIds.get(ast);
    if (id === undefined) throw new Error('DOCX history entry is unavailable');
    return id;
  }
  let nextStateId = 1;
  // After undo and a new branch the published cursor can fall outside the
  // replay log. Its recovery base then differs from the on-disk document.
  let savedStateId = originalBytes && !options.recoveryBaseIsDirty ? 0 : -1;
  const outputs = new WeakMap<Uint8Array, DocxSaveToken>();
  const receipts = new WeakSet<DocxSaveToken>();
  const datedOutputs = new WeakMap<DocxSaveToken, DocxSnapshot & {time:string}>();
  let confirmedTime: string | undefined;

  let outputSequence = 0;
  let confirmedSequence = 0;
  let typing: TypingRun | undefined;
  // Joining adjacent insertions is a property of the live editing sequence.
  // Never infer it solely from an author's name in a previously opened file.
  let trackedInsertion: {id:string; paragraphId:string; revision:number} | undefined;
  type Receipt = ReturnType<typeof mutate> & {sessionId:string; requestId?:string};
  const retries = new Map<string, {digest:string; receipt:Receipt}>();
  function requireOpen() {
    if (!documentAst) throw Object.assign(new Error('DOCX session is closed'), { code:'docx-closed' });
    return documentAst;
  }
  function publish(ast: WordSessionSnapshot) {
    retireDocxLayouts(ast);
    for (const projection of reviewProjections.get(ast)?.values()??[]) retireDocxLayouts(projection);
    if (!stateIds.has(ast)) stateIds.set(ast, nextStateId++);
    revision++;
    docxStage('publish', revision);
  }
  let encryptedSource = options.encryptedSource === true;
  let sourceByteLength = options.sourceByteLength ?? originalBytes?.length ?? 0;
  // Keep one parsed donor for consecutive inserts in this session only.
  const importCache = new Map<string,import('./wordTypes.js').WordDonor>();
  const sessionId = `docx:${randomUUID()}`;
  const snapshotKey = () => JSON.stringify(confirmedTime ? [sessionId,revision,confirmedTime] : [sessionId,revision]);
  const sourceDigest = originalBytes ? sha256Hex(originalBytes) : undefined;

  const snapshot = (): DocxSnapshot => Object.freeze({ ast: requireOpen(), sourceEntries });
  const materializedEntries = () => {
    const documentAst = requireOpen();
    return compileDocxPackageEntries(documentAst.xmlParts, sourceEntries, 'incremental', documentAst.embeddedWorkbooks);
  };
  const restore = (value: DocxSnapshot) => {
    documentAst = value.ast;
    sourceEntries = value.sourceEntries;
  };
  const state = () => {
    const documentAst = requireOpen();
    return Object.freeze({
      id: sessionId, filePath, format: 'docx', sourceHash: sourceDigest,
      revision, cursor, stateId: stateIdOf(documentAst), savedStateId, dirty: stateIdOf(documentAst) !== savedStateId,
      canUndo: cursor > 0, canRedo: cursor < history.length,
    });
  };
  const applyOne = (working: DocxSnapshot, command: WordDocumentEditCommand, adjacentId?: string): DocxDraft => {
    const { container, xmlParts } = working.ast;
    const repair = container.contentTypes?.diagnostics?.some(d => d.code === 'duplicate-default')
      && !container.signatureInspection.signatures.length && !container.specialParts.signatures.length
      && consolidateDocxDefaults(xmlParts);
    const input = repair ? { ...working, ast: parseDocxDocumentAst(working.sourceEntries, filePath,
      { xmlParts: repair.parts, source: working.ast }) } : working;
    const next = editDraft(input, command, adjacentId);
    if (next.ast === input.ast) return repair ? { ...working, result: next.result } : next;
    if (!next.ast || !next.sourceEntries) throw new Error('Incomplete DOCX edit result');
    assertTextMarkup(next.ast, next.ast.container, next.sourceEntries,command.kind==='word.updateInk'
      ? {kind:'ink',drawingId:command.drawingId,changedParts:next.result.changedParts} : undefined);
    if (!repair || next.result.changedParts.includes(repair.path)) return next;
    const changedParts = Object.freeze([...next.result.changedParts, repair.path].sort());
    return { ...next, result: Object.freeze({ ...next.result, changedParts }) };
  };
  const editDraft = (working: DocxSnapshot, command: WordDocumentEditCommand, adjacentId?: string): DocxDraft => {
    if (command.kind === 'word.pasteParagraphs' && command.fragment !== undefined) {
      const { paragraphId, startOffset, endOffset, target, expectedText, fragment, styleMode = 'source' } = command;
      const { word } = working.ast;
      const host = word.blocks.find(p => p.id === paragraphId && p.type === 'paragraph');
      if (host?.type !== 'paragraph' || !Number.isInteger(startOffset) || !Number.isInteger(endOffset)
          || startOffset < 0 || endOffset < startOffset || endOffset > host.text.length
          || command.paragraphs !== undefined || !['source', 'destination'].includes(styleMode)) {
        throw new Error('Invalid DOCX clipboard destination');
      }
      if (word.trackChanges) throw new Error('Turn off change tracking before pasting a DOCX fragment');
      if (!fragment || JSON.stringify(fragment).length > 16_000_000) throw new Error('Invalid DOCX clipboard fragment');
      const selection = { paragraphId, startOffset, endOffset, ...optionalField('target', target), ...optionalField('expectedText', expectedText) };
      checkTextTarget(word, { kind: 'word.editTextSelection', ...selection });
      const commands = planWordFragment(fragment, styleMode, selection, word.styleSheet?.styles ?? [],
        endOffset < host.text.length, word.bookmarks.map(mark => mark.name),
        nextDocumentParagraphId, Boolean(host.numberingId));
      // Run only the typed edits produced by the planner. Keep the draft private
      // until every imported reference has been validated against its new owner.
      const batch: WordCommand<'document.batch'> = { kind: 'document.batch', commands };
      const steps: DocxChange[] = [];
      for (const child of validateDocumentBatch(batch)) {
        const prior = working.ast.word;
        assertWordReadOnlyRangeEdit(prior, child);
        const draft = applyOne(working, child);
        working = draft;
        steps.push({ ...draft.result, positionChanges: textPositionChanges(prior, working.ast.word, child) });
      }
      return { ...working, result: mergeChangeResults(batch, steps) };
    }
    checkTextTarget(working.ast.word, command);
    const wordCommand = command.kind.startsWith('word.');
    if (!wordCommand && !supportsDocxPartEdit(command)) throw new Error(`DOCX does not support edit command ${command.kind}`);
    const change = wordCommand ? prepareDocxCommand(working.ast, command, { filePath, sourceByteLength }) : undefined;
    const { ast: _plannedAst, writeCommand = command, skipWrite, ...metadata } = change ?? {};
    if (skipWrite) {
      const result = partChangeResult(command, []);
      return { ...working, result: change?.diagnostics?.length
        ? Object.freeze({ ...result, diagnostics: change?.diagnostics }) : result };
    }
    const local = editInlineParagraph(working.ast, writeCommand, working.sourceEntries);
    if (local === working.ast) return { ...working, result: partChangeResult(command, []) };
    if (local) {
      docxStage('native-operation',writeCommand.kind);
      docxStage('project-paragraph');
      const parts = [local.mainPart.path];
      const result = command.kind === 'word.editTextSelection'
        ? { ...metadata, changedParts: Object.freeze(parts), changed: true, ast: local }
        : { ...partChangeResult(command, parts), ...metadata, changed: true, ast: local };
      return { ...working, ast: local, result: Object.freeze(result) };
    }
    const native = writeCommand.kind === 'word.insertDocumentContent' ? {...writeCommand, destination: filePath}
      : writeCommand.kind === 'word.setParagraph' ? omitUndefined({...writeCommand, adjacentInsertionId: adjacentId}) : writeCommand;
    const edit = editDocxParts(working.ast, working.sourceEntries, native, options.clock, importCache);
    if (!edit.changedParts.length) return { ...working, result: partChangeResult(command, []) };
    const ast = parseDocxDocumentAst(edit.entries, filePath,
      { xmlParts: edit.xmlParts, source: working.ast, embeddedWorkbooks: edit.embeddedWorkbooks });
    const result = { ...partChangeResult(command, edit.changedParts), ...metadata,
      ...(edit.diagnostics ? {diagnostics:Object.freeze([...(change?.diagnostics??[]), ...edit.diagnostics])} : {}),
      changed: true, ast };
    return { ast, sourceEntries: edit.entries, result: Object.freeze(result) };
  };
  const execute = (command: WordDocumentEditCommand, signal?: AbortSignal): DocxTransaction => {
    const documentAst = requireOpen();
    const commands = command.kind === 'document.batch' ? validateDocumentBatch(command) : [command];
    let working: DocxSnapshot = { ast: documentAst, sourceEntries };
    const results: DocxChange[] = [];
    for (const [index, input] of commands.entries()) {
      signal?.throwIfAborted();
      // A backwards selection has a trailing anchor. Validate permissions,
      // change the text and derive the resulting caret in document order.
      const nested = input.kind === 'word.splitAtSelection' && input.startOffset > input.endOffset
        ? { ...input, startOffset: input.endOffset, endOffset: input.startOffset } : input;
      const operation = /^(?:word|document)\.[a-zA-Z0-9]{1,80}$/.test(nested.kind) ? nested.kind : 'invalid';
      docxStage('command-start', operation);
      try {
        const before = working.ast;
        // A final mark is reversible. Require the editor or Agent to remove
        // it explicitly before changing content, including inside a batch.
        const final=before.container.properties?.custom?.find(property =>
          property.name?.toLowerCase()==='_markasfinal' && ['true','1'].includes(String(property.value).toLowerCase()));
        if (final && nested.kind!=='document.removeDigitalSignatures' &&
            !(nested.kind==='word.setCustomProperty' && nested.name===final.name && nested.remove===true))
          throw Object.assign(new Error('此文档已定稿，请先选择继续编辑。'),{code:'docx-marked-final'});
        assertWordReadOnlyRangeEdit(before.word, nested);
        // Finishing review is a single undo step. Only allow stopping as the
        // last step after resolving every change, never before an untracked edit.
        const finishesReview = index === 1 && commands.length === 2 && commands[0]?.kind === 'word.resolveRevisions'
          && results[0]?.changed && before.word.revisions.length === 0;
        if ('materializeDirect' in nested && nested.materializeDirect === true || (before.word.trackChanges && commands.length > 1
          && nested.kind === 'word.setTrackChanges' && nested.enabled === false && !finishesReview))
          throw new Error('Turn off change tracking explicitly before editing untracked text');
        const adjacent = command.kind === 'word.setParagraph' && trackedInsertion?.revision === revision
          && trackedInsertion.paragraphId === command.paragraphId && stateIdOf(documentAst) !== savedStateId
          ? trackedInsertion.id : undefined;
        const draft = withWordIdentifiers(before, operation, () => applyOne(working, nested, adjacent));
        working = draft;
        docxStage(draft.result.changed ? 'command-changed' : 'command-noop');
        results.push(draft.result.changed ? { ...draft.result,
          positionChanges: draft.result.positionChanges ?? textPositionChanges(before.word, working.ast.word, nested) } : draft.result);
      } catch (error) {
        docxStage('command-rejected');
        if (command.kind !== 'document.batch') throw error;
        throw Object.assign(new Error('DOCX batch command ' + (index + 1) + ' (' + nested.kind + '): ' + (error instanceof Error ? error.message : String(error)),
          { cause: error }), { commandIndex: index, commandKind: nested.kind,
            target: commandLocation(nested) });
      } finally {
        docxStage('command-end', operation);
      }
    }
    signal?.throwIfAborted();
    const result = mergeChangeResults(command, results);
    const bindings = result.changed && compileBindingChanges(documentAst, working.ast, result.changedParts);
    if (!bindings) return { working, result };
    signal?.throwIfAborted();
    const draft = working.ast;
    const ast = parseDocxDocumentAst(working.sourceEntries, filePath, { xmlParts: bindings.parts, source: draft, ...optionalField('signal', signal) });
    assertTextMarkup(ast, ast.container, working.sourceEntries);
    const changedParts = Object.freeze([...new Set([...result.changedParts, ...bindings.owners])].sort());
    return { working: { ast, sourceEntries: working.sourceEntries }, result: Object.freeze({ ...result, changedParts }) };
  };
  const checkWritable = (command: WordDocumentEditCommand) => {
    const documentAst = requireOpen();
    if (command.kind !== 'document.removeDigitalSignatures' && documentAst.container.signatureInspection.signatures.length) {
      throw Object.assign(new Error('This OOXML package is digitally signed and is read-only until its signatures are explicitly removed'),
        { code:'docx-signed' });
    }
  };
  const conflict = (expectedRevision: number) => Object.assign(new Error('DOCX revision conflict'),
    { code:'docx-revision-conflict', expectedRevision, revision, action:'refresh' });
  const mutate = (command: WordDocumentEditCommand, { derived = false, signal, prepared, typingGroup, mergeTyping, wordParagraphUpdate, typingCount }: DocxEditContext & { derived?: boolean; prepared?: DocxTransaction } = {}) => {
    checkWritable(command);
    const before = snapshot();
    const historyBefore = derived ? [...history] : undefined;
    const baseRevision = revision;
    const { working, result } = prepared ?? execute(command, signal);
    requireOpen();
    signal?.throwIfAborted();
    if (revision !== baseRevision) throw conflict(baseRevision);
    if (!result.changed) return Object.freeze({ ...result, revision, baseRevision, stateId: stateIdOf(before.ast),
      ...(derived ? { rollback: () => undefined } : {}) });
    const paragraphUpdate = wordParagraphUpdate && command.kind === 'word.editTextSelection'
      ? inlineParagraphProjection(before.ast, working.ast, command.paragraphId) : undefined;
    const next = !derived && !prepared ? typingRun(command,typingGroup,baseRevision+1,outputSequence,typingCount) : undefined;
    const merge = mergeTyping !== false && cursor > 0 && cursor === history.length && stateIdOf(before.ast) !== savedStateId
      && command.kind==='word.editTextSelection' && joinsTyping(typing,next,command.startOffset);
    if (merge && next && typing) next.count+=typing.count;
    typing=next;
    trackedInsertion = undefined;
    if (!derived && command.kind === 'word.setParagraph' && before.ast.word.trackChanges) {
      const prior = new Map(before.ast.word.revisions.map(item => [item.id, item.text]));
      const changes = working.ast.word.revisions.filter(item => item.paragraphId === command.paragraphId
        && (!prior.has(item.id) || prior.get(item.id) !== item.text));
      if (changes.length === 1 && changes[0]?.type === 'insert') {
        trackedInsertion = { id: changes[0].id, paragraphId: command.paragraphId, revision: baseRevision + 1 };
      }
    }
    documentAst = working.ast;
    sourceEntries = working.sourceEntries;
    publish(working.ast);
    const receipt = Object.freeze({ ...result, revision, baseRevision, stateId: stateIdOf(working.ast),
      ...(paragraphUpdate ? {paragraphUpdate} : {}),
      ...(next ? {typingGroup:next.id,historyMerged:merge} : {}) });
    if (!historyBefore) {
      const prior = history[cursor-1];
      if (merge && prior) {
        history[cursor-1] = Object.freeze({before:prior.before, after:snapshot()});
        if (maxResourceBytes !== Infinity) historyUsage(true);
        return receipt;
      }
      if (cursor < history.length) history.length = cursor;
      history.push(Object.freeze({ before, after: snapshot() }));
      cursor += 1;
      if (maxResourceBytes !== Infinity) historyUsage(true);
      else if (cursor>maxEntries) discardPrefix(cursor-maxEntries);
      return receipt;
    }
    const previous = history[cursor - 1];
    const following = history[cursor];
    if (previous) history[cursor - 1] = Object.freeze({ ...previous, after: snapshot() });
    if (following) history[cursor] = Object.freeze({ ...following, before: snapshot() });
    let active = true;
    return Object.freeze({ ...receipt, rollback() {
      if (!active) return;
      if (revision !== receipt.revision || !documentAst) throw new Error('DOCX derived rollback is stale');
      active = false;
      restore(before);
      history = historyBefore;
      publish(requireOpen());
    } });
  };
  // A field's cache belongs to the compiled revision. Do not advance the
  // session clock for previews, cancelled writes or out-of-order receipts.
  function stageSave(input: DocxSnapshot, stamp?: string, refresh=true) {
    const {ast} = input;
    const targets = (ast.word.fields??[]).filter(f => f.sourcePartPath===ast.container.documentPart
      && /^\s*SAVEDATE(?:\s|\\|$)/iu.test(f.instruction??''));
    if (!targets.length || ast.container.signatureInspection?.signatures?.length ||
        ast.container.coreDiagnostics?.some(issue => issue.name==='modified' || issue.code==='invalid-core-root')) return;
    const time=stamp ?? (options.clock?.now() ?? new Date()).toISOString();
    if (!refresh && ast.container.properties?.core?.modified===time) return;
    let working = applyOne(input,saveTimeProperty(time));
    if (refresh && !ast.word.settings?.documentProtection?.enforcement && !ast.word.trackChanges) {
      const fieldIds=targets.filter(f =>!f.locked && !f.hiddenByParent && !f.nestedFieldIds?.length).map(f =>f.id);
      if (fieldIds.length) working=applyOne(working,{kind:'word.refreshFields',fieldIds});
    }
    return {time,ast:working.ast,sourceEntries:working.sourceEntries};
  }
  function restoreHistory(value: DocxSnapshot) {
    const stateId=stateIdOf(value.ast);
    const dated=confirmedTime ? stageSave(value,confirmedTime,stateId===savedStateId) : undefined;
    if (dated) stateIds.set(dated.ast,stateId);
    restore(dated??value);
  }
  const serializePackage = (encrypt?: (plain: Buffer) => Buffer, forSave=false) => {
    const input=snapshot();
    // A compiler listener or an encryption provider can re-enter the editor.
    // Bind the acknowledgement to the *input* and order requests by start,
    // even when a newer serialization completes before this one.
    const stateId = stateIdOf(input.ast);
    const sequence = ++outputSequence;
    const staged=forSave && stageSave(input);
    const {ast,sourceEntries:resources}=staged || input;
    if (originalBytes && ast === originalAst && resources instanceof DocxPartStore) resources.validate();
    const plain = originalBytes && ast === originalAst ? Buffer.from(originalBytes)
      : compileDocxArchive(ast, resources, 'incremental', originals);
    const output = encrypt ? encrypt(plain) : plain;
    requireOpen();
    const token = Object.freeze({ stateId, byteLength: output.length, sequence });
    outputs.set(output, token);
    receipts.add(token);
    if (staged) datedOutputs.set(token,staged);
    return output;
  };
  const restoreCleanCursor = () => {
    requireOpen();
    typing = undefined;
    savedStateId = stateIdOf(requireOpen());
  };
  const acceptSaved = (token: DocxSaveToken) => {
    const documentAst = requireOpen();
    if (!receipts.delete(token)) throw new Error('Unknown DOCX output');
    if (token.sequence <= confirmedSequence) return;
    confirmedSequence = token.sequence;
    sourceByteLength = token.byteLength;
    const staged=datedOutputs.get(token);
    if (staged) {
      confirmedTime=staged.time;
      const stateId=stateIdOf(documentAst);
      const applied=token.stateId===stateId ? staged : stageSave(snapshot(),confirmedTime,false);
      if (applied) {
        // A preview prepared against the previous metadata cannot be
        // confirmed without reverting the newly committed save time.
        plans=new WeakMap<object, DocxTransaction & { operation: WordDocumentEditCommand }>();
        retireDocxLayouts(documentAst);
        stateIds.set(applied.ast,stateId);
        restore(applied);
      }
      datedOutputs.delete(token);
    }
    typing = undefined;
    savedStateId = token.stateId;
  };

  const submit = (command: WordDocumentEditCommand, context: DocxEditContext = {}, derived = false, prepared?: DocxTransaction): Receipt => {
    requireOpen();
    const { expectedRevision, sessionId: owner, requestId, signal } = context;
    signal?.throwIfAborted();
    if (owner !== undefined && owner !== sessionId) throw Object.assign(new Error('DOCX session mismatch'), {code:'docx-session-mismatch'});
    let digest: string | undefined;
    if (requestId !== undefined) {
      if (derived || typeof requestId !== 'string' || !requestId || requestId.length > 256) throw new TypeError('Invalid DOCX request ID');
      digest = sha256Hex(Buffer.from(JSON.stringify([expectedRevision, command, context.typingGroup,context.typingCount,context.wordParagraphUpdate])));
      const previous = retries.get(requestId);
      if (previous) {
        if (previous.digest !== digest) throw new Error('DOCX request ID conflict');
        return previous.receipt;
      }
    }
    if (expectedRevision !== undefined && expectedRevision !== revision) {
      throw conflict(expectedRevision);
    }
    const result = mutate(resolveDocxReferences(command,snapshotKey()), { ...optionalField('signal', signal), derived, ...optionalField('prepared', prepared),
      ...optionalField('typingGroup', context.typingGroup), ...optionalField('mergeTyping', context.mergeTyping), ...optionalField('wordParagraphUpdate', context.wordParagraphUpdate), ...optionalField('typingCount', context.typingCount) });
    const receipt = Object.freeze({ ...result, sessionId, ...(requestId ? { requestId } : {}) });
    if (requestId !== undefined && digest !== undefined) {
      if (retries.size >= 128) {
        const oldest = retries.keys().next();
        if (!oldest.done) retries.delete(oldest.value);
      }
      retries.set(requestId, { digest, receipt });
    }
    return receipt;
  };

  // Keep staged resources private. A plan is valid only for the exact
  // committed version that produced it, even if undo returns the same nodes.
  const plan = (command: WordDocumentEditCommand, context: DocxEditContext = {}) => {
    const {signal, sessionId: owner, expectedRevision = revision, requestId} = context;
    checkWritable(command);
    signal?.throwIfAborted();
    if (owner !== undefined && owner !== sessionId) throw Object.assign(new Error('DOCX session mismatch'), {code:'docx-session-mismatch'});
    if (expectedRevision !== revision) throw conflict(expectedRevision);
    if (requestId !== undefined && retries.has(requestId)) throw new Error('DOCX request ID already committed');
    const operation = structuredClone(resolveDocxReferences(command,snapshotKey()));
    const key = {};
    const contents = (operation?.kind === 'document.batch' && isList(operation.commands) ? operation.commands : [operation]).some(item =>
      ['word.refreshFields', 'word.insertHeadingContents', 'word.updateHeadingContents', 'word.refreshReferencedContents'].includes(item?.kind));
    const pagination = contents ? docxPaginationVersion(requireOpen(),context.viewId) : undefined;
    plans.set(key,{...execute(operation,signal),operation});
    let confirmed: Receipt | undefined;
    const current = () => {
      requireOpen();
      const draft=plans.get(key);
      if (!draft) throw Object.assign(new Error('DOCX preview is no longer active'), {code:'docx-preview-closed'});
      signal?.throwIfAborted();
      if (expectedRevision !== revision) {
        plans.delete(key);
        throw conflict(expectedRevision);
      }
      if (contents && docxPaginationVersion(requireOpen(),context.viewId) !== pagination) {
        plans.delete(key);
        throw Object.assign(new Error('目录预览的分页结果已过期，请重新分页后更新。'), {code:'docx-layout-stale',retryable:true});
      }
      return draft;
    };
    const summary = current().result;
    return Object.freeze({
      ...summary, sessionId, baseRevision:expectedRevision,
      ast: () => current().working.ast,
      discard() { plans.delete(key); },
      confirm() {
        requireOpen();
        if (confirmed) return confirmed;
        const checked = current();
        confirmed = submit(checked.operation,{...optionalField('signal', signal),sessionId,expectedRevision,...optionalField('requestId', requestId)},false,checked);
        plans.delete(key);
        return confirmed;
      },
    });
  };
  const session = {
    state,
    editAttachedDocx(drawingId:string) {
      const documentAst = requireOpen();
      const object=documentAst.word.blocks.find(block=>'drawingKind' in block && block.drawingKind==='embedded-object'&&block.drawingId===drawingId);
      const file=object && 'attachmentName' in object && object.attachmentName && object.partPath && sourceEntries.get(object.partPath);
      const payload=file&&readOfficeFileAttachment(file);
      if(!payload||!/[.]docx$/iu.test(payload.name)||payload.name!==object.attachmentName)
        throw new Error('Select an embedded DOCX file attachment');
      const expectedRevision=revision;
      let child: ReturnType<typeof createDocxDocumentSession> | undefined=createDocxDocumentSession(payload.name,Buffer.from(payload.bytes),{...optionalField('clock', options.clock),archiveLimits:options.archiveLimits});
      const cancel=()=>{
        childEditors.delete(cancel);
        child?.close();
        child=undefined;
      };
      childEditors.add(cancel);
      const current=()=>{
        requireOpen();
        if(!child)throw Object.assign(new Error('DOCX attachment editor closed'),{code:'docx-closed'});
        return child;
      };
      return Object.freeze({
        read:(selector: Record<string, unknown>)=>current().read(selector),
        apply:(command: WordDocumentEditCommand)=>current().apply(command),
        undo:()=>current().undo(),redo:()=>current().redo(),cancel,
        confirm:()=>{
          const editor=current();
          if(revision!==expectedRevision)throw conflict(expectedRevision);
          if(!editor.state().dirty){cancel();return {changed:false}}
          // Explicit child save. The parent still owns an unsaved AST and a
          // single history entry. Failed validation keeps the child open.
          const bytes=editor.save();
          const result=session.apply({kind:'word.replaceFileAttachment',drawingId,fileName:payload.name,
            base64:Buffer.from(bytes).toString('base64')},{sessionId,expectedRevision});
          cancel();
          return result;
        },
      });
    },
    plan(command: WordDocumentEditCommand,context?: DocxEditContext) {
      try {return plan(command,context)} catch(error) {docxFailure(error)}
    },
    historyUsage: () => historyUsage(),
    historyInfo: () => ({undo:cursor,redo:history.length-cursor,discarded}),
    replay(command: WordDocumentEditCommand) {
      // Journal records already include merged typing as a single command.
      try {return submit(command,{mergeTyping:false})} catch(error) {docxFailure(error)}
    },
    read(selector?: Record<string, unknown>,signal?: AbortSignal) {
      signal=activeSignal(signal);
      const key = snapshotKey();
      try {
        const result=selector===undefined ? readDocxAgentOverview(requireOpen(),key,signal)
          : readDocxAgentView(session.reviewAst(selector?.reviewMode),selector,key,signal);
        requireOpen();
        return result;
      } catch(error) {docxFailure(error)}
    },
    ast: requireOpen,
    encrypted() { requireOpen(); return encryptedSource; },
    // The bridge may clone the bytes before acknowledging a write. Bind the
    // opaque token to the exact compilation, not the latest output in time.
    outputReceipt(bytes:Uint8Array) {
      const documentAst = requireOpen();
      const token=outputs.get(bytes);
      if (token) return token;
      // The host can publish its unchanged original without compiling.
      // This includes encrypted input whose plaintext must remain private.
      if (documentAst!==originalAst || sha256Hex(bytes)!==(options.encryptedDigest??sourceDigest))
        throw new Error('Word 原件与当前修订不符');
      const original=Object.freeze({stateId:stateIdOf(documentAst),byteLength:bytes.length,sequence:++outputSequence});
      receipts.add(original);
      return original;
    },
    apply(command: WordDocumentEditCommand,context?: DocxEditContext) {
      try {return submit(command,context)} catch(error) {docxFailure(error)}
    },
    applyDerived(command: WordDocumentEditCommand,context?: DocxEditContext) {
      try {return submit(command,context,true)} catch(error) {docxFailure(error)}
    },
    undo() {
      requireOpen();
      const entry = history[cursor - 1];
      if (!entry) return false;
      restoreHistory(entry.before);
      cursor -= 1;
      publish(requireOpen());
      return true;
    },
    redo() {
      requireOpen();
      const entry = history[cursor];
      if (!entry) return false;
      restoreHistory(entry.after);
      cursor += 1;
      publish(requireOpen());
      return true;
    },
    serialize() {
      requireOpen();
      if (encryptedSource) throw new Error('This session came from an encrypted source; use serializeEncrypted to avoid exposing plaintext');
      return serializePackage();
    },
    save() {
      requireOpen();
      if (encryptedSource) throw new Error('This session came from an encrypted source; use saveEncrypted to avoid silently writing plaintext');
      const output = serializePackage();
      acceptSaved(session.outputReceipt(output));
      return output;
    },
    serializeForSave(password?: string,signal?: AbortSignal) {
      requireOpen();
      signal?.throwIfAborted();
      if (password!==undefined) return session.serializeEncrypted({password},true);
      if (encryptedSource) throw new Error('Cannot save an encrypted source without its password');
      return serializePackage(undefined,true);
    },
    serializeEncrypted(encryptionOptions: EncryptionOptions = {}, forSave=false) {
      return serializePackage(plain => encryptOfficeOpenXmlPackage(plain, {
        ...encryptionOptions,
        cryptography: encryptionOptions.cryptography ?? options.cryptography ?? officeCryptography,
        entropy: encryptionOptions.entropy ?? options.entropy ?? officeEntropy,
      }),forSave);
    },
    saveEncrypted(encryptionOptions: EncryptionOptions = {}) {
      const output = session.serializeEncrypted(encryptionOptions);
      acceptSaved(session.outputReceipt(output));
      encryptedSource = true;
      return output;
    },
    saveAs(targetPath: string) {
      const documentAst = requireOpen();
      if (documentAst.preview.wordPackage.expectedExtension !== extname(targetPath).toLowerCase()) throw new Error(`Cannot save Word session as ${targetPath}`);
      return session.save();
    },
    restoreCleanCursor,
    acceptSaved,
    async convertConformance(target: WordConformance, publish?: DocxPublisher, password?: string, signal?: AbortSignal) {
      signal=activeSignal(signal);
      const { convertWordConformance } = await import('./wordConformanceConversion.js');
      signal?.throwIfAborted();
      const source = requireOpen().word.documentFamily;
      const { report, output } = convertWordConformance(materializedEntries(), source, target, signal);
      if (output && publish) {
        signal?.throwIfAborted();
        const packageBytes = writeOoxmlArchive(output);
        if (encryptedSource && !password) throw new Error('Word 转换副本缺少原文档的打开密码');
        publish(encryptedSource ? encryptOfficeOpenXmlPackage(packageBytes, {
          ...optionalField('password', password), cryptography: options.cryptography ?? officeCryptography, entropy: options.entropy ?? officeEntropy,
        }) : packageBytes);
      }
      return report;
    },
    async validateSchema(signal?: AbortSignal, partPath?: string) {
      signal=activeSignal(signal);
      const { validateDocxEdition } = await import('./wordSchemaEdition.js');
      signal?.throwIfAborted();
      const entries = materializedEntries();
      const { parts } = readWordPackage(entries);
      const selected = partPath === undefined ? parts : parts.filter(item => item.path === partPath);
      if (partPath !== undefined && !selected.length) throw new Error('当前 Word 文档中没有此部件');
      const documentAst = requireOpen();
      const result=validateDocxEdition(entries, selected, documentAst.word.documentFamily === 'strict' ? 'strict' : 'transitional', documentAst.xmlParts, signal);
      requireOpen();
      return result;
    },
    inspectSourceAttributes(request: Parameters<typeof sourceAttributes>[4] & {part?:string}, signal?: AbortSignal): WordSourceAttributes {
      signal?.throwIfAborted();
      const documentAst = requireOpen();
      const mainPart = documentAst.container.documentPart;
      const parts = wordSourceParts(documentAst.source.parts, mainPart);
      const working = state().dirty;
      if (request.part === undefined) return { kind: 'parts', parts, mainPart, working };
      const chosen = parts.find(part => part.path === request.part);
      if (!chosen) throw new Error('请选择当前 Word 文档中的 XML 部件');
      const xml = documentAst.xmlParts.find(part => part.path === chosen.path) ?? readDocxXmlPart(chosen.path, sourceEntries);
      return sourceAttributes(xml, sessionId + '/' + revision, chosen, working, request, signal);
    },
    inspectionScope() {
      const documentAst = requireOpen();
      return inspectionScope(documentAst);
    },
    publishInspectionCopy(mode: 'clean'|'reviewers',publish: DocxPublisher,signal?: AbortSignal) {
      const active=activeSignal(signal);
      active.throwIfAborted();
      const source = requireOpen(), {container,word}=source;
      const clean=mode==='clean';
      if(typeof publish!=='function'||(!clean&&mode!=='reviewers'))throw new Error('请选择另存的检查范围。');
      const final=container.properties?.custom?.some(item =>item.name?.toLowerCase()==='_markasfinal' &&
        ['true','1'].includes(String(item.value).toLowerCase()));
      if(encryptedSource||final||container.identity!=='document'||container.signatureInspection.signatures.length||
          word.settings?.documentProtection?.enforcement||word.contentControls?.some(c =>c.lock&&c.lock!=='unlocked')||
          container.parts.some(p =>/vbaProject|vbaData|activeX\//iu.test(p.path)||/vbaProject/iu.test(p.contentType ?? '')))
        throw new Error('请选择未加密、未签名、未受保护且不含宏的 DOCX 文档。');
      // Run the native revision/identity edits without committing a plan or
      // moving the live undo cursor. The copy sees unsaved source edits.
      const ids=word.revisions.filter(r =>r.type!=='move-to'||!r.pairedRevisionId).map(r =>r.id);
      const candidate=clean
        ? (ids.length?execute({kind:'word.resolveRevisions',scope:{ids},resolution:'accept'},active).working:snapshot())
        : execute({kind:'word.anonymizeReviewers',confirm:true},active).working;
      let {ast,sourceEntries:entries}=candidate;
      if(clean){
        const edited=cleanInspectionParts(ast,entries,active);
        entries=edited.entries;
        ast=parseDocxDocumentAst(entries, filePath, { xmlParts: edited.parts, source: ast, signal: active });
      }
      active.throwIfAborted();
      const bytes=compileDocxArchive(ast,entries);
      const cold=createDocxDocumentSession(filePath,bytes,{signal:active,archiveLimits:options.archiveLimits});
      try{checkInspectionCopy(source,cold.ast(),clean)}
      finally{cold.close()}
      active.throwIfAborted();
      if(source!==documentAst)throw new Error('文档已更改，请重新检查。');
      publish(bytes);
    },
    compressCopy({pictures,whole,discard,publish}: DocxCompressionRequest,signal?: AbortSignal) {
      const documentAst = requireOpen();
      signal?.throwIfAborted();
      const {container,word}=documentAst;
      if(encryptedSource||container.identity!=='document'||container.signatureInspection.signatures.length||
          word.settings?.documentProtection?.enforcement||word.trackChanges)
        throw new Error('请使用未加密、未签名、未受保护且未开启修订的 DOCX 文件。');
      if(!isList(pictures)||typeof whole!=='boolean'||typeof discard!=='boolean'||!whole&&!pictures.length)
        throw new Error('请选择压缩方式和图片。');
      // Rebuild just the native raster replacements. No arbitrary caller
      // command is executed and no edits are published into the source.
      const seen=new Set<string>();
      const commands=pictures.map(({drawingId,base64,mimeType}): WordCommand<'word.replaceImage'>=>{
        if(typeof drawingId!=='string'||!drawingId||seen.has(drawingId)||typeof base64!=='string'||
            (mimeType!=='image/png'&&mimeType!=='image/jpeg'))throw new Error('图片压缩目标无效。');
        seen.add(drawingId);
        return {kind:'word.replaceImage',drawingId,base64,mimeType,preservePhotoSource:!discard,
          fileName:'image-'+drawingId+(mimeType==='image/png'?'.png':'.jpg'),
          ...(discard?{crop:{top:0,bottom:0,left:0,right:0}}:{})};
      });
      const candidate=commands.length?execute({kind:'document.batch',commands},signal).working:snapshot();
      signal?.throwIfAborted();
      // Repack the whole package only on request. Picture-only mode retains
      // original compressed payloads for every unchanged part.
      const bytes=compileDocxArchive(candidate.ast,candidate.sourceEntries,'incremental',(whole?undefined:originals),whole?9:6);
      signal?.throwIfAborted();
      if(typeof publish==='function')publish(bytes);
      return {sourceSize:sourceByteLength,size:bytes.byteLength};
    },
    publishWordContainer(target: '.docx'|'.dotx',publish: DocxPublisher,signal?: AbortSignal) {
      const documentAst = requireOpen();
      signal?.throwIfAborted();
      const {container}=documentAst;
      const identity=target==='.dotx'?'template':target==='.docx'?'document':undefined;
      if(!identity||container.identity!==(identity==='template'?'document':'template')||
          encryptedSource||container.signatureInspection.signatures.length||
          container.parts.some(p =>/vbaProject|vbaData/iu.test(p.path)||/vbaProject/iu.test(p.contentType ?? '')))
        throw new Error('仅支持无宏、未签名、未加密的 DOCX 与 DOTX 之间另存副本。');
      const ast=wordContainerAst(documentAst,sourceEntries,filePath.replace(/\.[^.]+$/u,target),identity);
      signal?.throwIfAborted();
      publish(compileDocxArchive(ast,sourceEntries,'incremental',originals));
    },
    composePages({range,additional,publish}: DocxPageRequest, signal?: AbortSignal) {
      const documentAst = requireOpen();
      if (encryptedSource || documentAst.container.identity!=='document' ||
          documentAst.container.signatureInspection.signatures.length ||
          documentAst.word.settings?.documentProtection?.enforcement ||
          documentAst.word.revisions?.length || documentAst.word.trackChanges ||
          documentAst.word.mailMergeSource || documentAst.container.parts.some(p =>/vbaProject|activeX\//iu.test(p.path)))
        throw new Error('请使用无保护、无待处理修订、宏、旧式控件和收件人源的 DOCX 副本。');
      // Selection, import, and compilation all run against private AST drafts.
      // No edit, undo cursor, or layout information is published to the input.
      let ast=documentAst,entries=sourceEntries;
      const apply=(plan: WordCommand<'word.extractPages'|'word.appendPages'>)=>{
        signal?.throwIfAborted();
        const next=editDocxParts(ast,entries,bindDerivedPlan(ast,plan),options.clock);
        ast=parseDocxDocumentAst(next.entries, filePath, { xmlParts: next.xmlParts, source: ast, embeddedWorkbooks: next.embeddedWorkbooks });
        entries=next.entries;
      };
      if(range?.first || range?.stopBefore)apply({kind:'word.extractPages',range});
      for(const {bytes,name} of additional)apply({kind:'word.appendPages',base64:bytes.toString('base64'),
        sourceName:name,destination:filePath});
      signal?.throwIfAborted();
      publish(compileDocxArchive(ast,entries));
    },
    exportMailMerge(request: WordMailMergeExportRequest, resourceUrlBuilder: ResourceUrlBuilder, signal?: AbortSignal) {
      const documentAst = requireOpen();
      if (encryptedSource) throw new Error('Export from an explicitly decrypted DOCX copy before merging recipients');
      return exportWordMailMerge(documentAst, sourceEntries, filePath, request, options.clock, activeSignal(signal), resourceUrlBuilder);
    },
    previewMailMerge(request: WordMailMergeOptions = {}, resourceUrlBuilder: ResourceUrlBuilder) {
      const documentAst = requireOpen();
      return projectWordMailMergeRecord(documentAst, sourceEntries, filePath, request, options.clock, resourceUrlBuilder);
    },
    layoutStatus() {
      return {...layoutCounts,pending:layoutRequests.size};
    },
    closeLayoutView(viewId='') {
      for(const id of [viewId,viewId+'/print'])layoutRequests.get(id)?.abort();
    },
    async scheduleWordFieldLayout(command: WordDocumentEditCommand, resourceUrlBuilder: ResourceUrlBuilder, signal?: AbortSignal,viewId='') {
      if(typeof viewId!=='string'||viewId.length>512)throw new Error('Word 视图标识无效');
      const documentAst = requireOpen();
      if (closedDocxView(documentAst,viewId) ||
          viewId.endsWith('/print') && closedDocxView(documentAst,viewId.slice(0,-6)))
        throw Object.assign(new Error('Word 视图已关闭'),{code:'docx-view-closed'});
      const caller=activeSignal(signal);
      caller.throwIfAborted();
      const expectedRevision=revision;
      const next=new AbortController();
      const active=AbortSignal.any([caller,next.signal]);
      const input=structuredClone(command);
      layoutRequests.get(viewId)?.abort();
      layoutRequests.set(viewId,next);
      layoutCounts.started++;
      try {
        // Multiple pagination requests in a single turn only need one draft.
        await yieldLayout();
        active.throwIfAborted();
        if(revision!==expectedRevision)throw conflict(expectedRevision);
        layoutCounts.projected++;
        const result=session.previewWordFieldLayout(input,resourceUrlBuilder,active);
        await yieldLayout();
        active.throwIfAborted();
        if(revision!==expectedRevision)throw conflict(expectedRevision);
        layoutCounts.published++;
        return result;
      } catch(error) {
        if(active.aborted)layoutCounts.cancelled++;
        throw error;
      } finally {
        if(layoutRequests.get(viewId)===next)layoutRequests.delete(viewId);
      }
    },
    previewWordFieldLayout(command: WordDocumentEditCommand, resourceUrlBuilder: ResourceUrlBuilder, signal?: AbortSignal) {
      const documentAst = requireOpen();
      // The dialog can place a TOC between the two halves of a paragraph.
      // Keep arbitrary edit batches out of this read-only pagination view.
      const steps=command?.kind==='document.batch' && isList(command.commands) ? command.commands : [];
      const [split,contents]=steps;
      const atCaret=steps.length===2 && split?.kind==='word.splitAtSelection' && split.startOffset===split.endOffset
        && split.startOffset>0 && contents?.kind==='word.insertHeadingContents' && !contents.before
        && split.paragraphId===contents.afterParagraphId;
      if (!atCaret && !['word.refreshFields', 'word.insertHeadingContents', 'word.updateHeadingContents', 'word.refreshReferencedContents'].includes(command?.kind)) {
        throw new Error('Select a DOCX pagination field or contents edit');
      }
      if (documentAst.container.signatureInspection.signatures.length) throw new Error('The signed DOCX must remain unchanged');
      const preview = plan(command,{...optionalField('signal', signal)});
      try {
        const projected=projectDocxDocumentAst(preview.ast(), filePath, resourceUrlBuilder);
        return command.kind==='word.refreshFields' && command.report && preview.diagnostics?.length ? {...projected, fieldDiagnostics:preview.diagnostics} : projected;
      }
      finally { preview.discard() }
    },
    previewReferencedWord(request: WordReferenceSource) {
      const documentAst = requireOpen();
      const source = readWordReferencedDocument(documentAst, request, filePath);
      return projectDocxDocumentAst(source, request.sourceName, () => '');
    },
    reviewAst(reviewMode?: unknown) {
      const documentAst = requireOpen();
      if (reviewMode !== 'final' && reviewMode !== 'original' || !documentAst.word.revisions.length) return documentAst;
      let previews = reviewProjections.get(documentAst);
      if (!previews) reviewProjections.set(documentAst, previews = new Map<string, WordSessionSnapshot>());
      let projection = previews.get(reviewMode);
      if (!projection) {
        const source = documentAst.mainPart;
        const draft = createDocxXmlPartDraft(source);
        projectWordReviewNodes(sourceEntries, source.path, draft.tree, documentAst.word.revisions,
          reviewMode === 'final' ? 'accept' : 'reject');
        const parts = documentAst.xmlParts.map(part => part === source ? draft.commit() : part);
        projection = parseDocxDocumentAst(sourceEntries, filePath, { xmlParts: parts, source: documentAst });
        previews.set(reviewMode, projection);
      }
      return projection;
    },
    preview(previewOptions: {reviewMode?: string; resourceUrlBuilder?: ResourceUrlBuilder} = {}) {
      const { reviewMode, resourceUrlBuilder } = previewOptions;
      const projection = session.reviewAst(reviewMode);
      const projected = projectDocxDocumentAst(projection, filePath, resourceUrlBuilder);
      const documentAst = requireOpen();
      const result = encryptedSource
        ? { ...projected, wordPackage: { ...projected.wordPackage, encryptedSource: true } }
        : projected;
      if (projection === documentAst) return result;
      return { ...result, word: { ...result.word, revisions: documentAst.word.revisions,
        ...(reviewMode === 'original' ? { reviewAnchors: originalReviewAnchors(documentAst.word, projection.word) } : {}) } };
    },
    readPart(partPath: string) {
      const normalized = normalizePartPath(partPath);
      if (!normalized) throw new Error(`Invalid OOXML part path: ${partPath}`);
      const documentAst = requireOpen();
      const child = documentAst.embeddedWorkbooks.find(item => item.path === normalized);
      if (child) return Buffer.from(compileDocxWorkbook(child, sourceEntries));
      const entries = docxArchiveView(sourceEntries, new Map(documentAst.xmlParts.map(part => [part.path, part])));
      const part = createOoxmlPartLookup(entries)(normalized);
      const bytes = part && entries.get(part);
      if (!bytes) throw new Error(`OOXML part is missing: ${partPath}`);
      return Buffer.from(bytes);
    },
    readPreviewResource(resourceId: string, nodeRef?: string) {
      requireOpen();
      try {
        checkDocxReference(nodeRef,snapshotKey(),'resources',resourceId);
      return docxRead('preview-resource', () => {
        const normalized = normalizePartPath(resourceId);
        if (!normalized || normalized !== resourceId) throw new Error(`Invalid OOXML preview resource path: ${resourceId}`);
        const documentAst = requireOpen();
        const resource = Object.hasOwn(documentAst.preview.resources, normalized)
          ? documentAst.preview.resources[normalized] : undefined;
        if (!resource) throw new Error(`OOXML preview resource was not found: ${resourceId}`);
        docxStage('read-resource');
        requireOpen();
        const part = createOoxmlPartLookup(sourceEntries)(normalized);
      const binary = part && sourceEntries.get(part);
        if (!binary) throw new Error('Missing DOCX resource: ' + resourceId);
        // The caller owns its copy. In particular a font decoder must not mutate a snapshot.
        const bytes = Buffer.from(binary);
        const embedding = [documentAst.word, documentAst.word.glossaryDefinitions]
          .flatMap(owner=>owner?.fonts??[]).flatMap(font => font.embeddings).find(font => font?.partPath === normalized);
        return Object.freeze(embedding ? readWordFontPart(bytes, 'contentType' in embedding && typeof embedding.contentType==='string' ? embedding.contentType : resource.mimeType, embedding.fontKey)
          : { bytes, mimeType: resource.mimeType });
      });
      } catch(error) {docxFailure(error)}
    },
    entries: () => materializedEntries(),
    close() {
      if (!documentAst) return;
      for(const cancel of childEditors)cancel();
      documentAst = undefined;
      plans=new WeakMap<object, DocxTransaction & { operation: WordDocumentEditCommand }>();
      lifetime.abort(Object.assign(new Error('DOCX session is closed'),{code:'docx-closed'}));
      importCache.clear();
      originalBytes = undefined; originalAst = undefined; originals = undefined; compressed.clear();
      sourceEntries = new Map<string, Uint8Array>(); history = []; cursor = 0; retries.clear(); typing=undefined;
    },
  };
  return Object.freeze(session);
}

export async function createDocxDocumentSessionWithPassword(filePath: string, input: Uint8Array, options: DocxSessionOptions = {}) {
  const { password, maxDecryptedBytes, maxEncryptedBytes, maxSpinCount, cryptography = officeCryptography, ...rest } = options;
  rest.signal?.throwIfAborted();
  const decrypted = await decryptOfficeOpenXmlPackage(input, {
    ...optionalField('password', password), cryptography,
    ...(maxDecryptedBytes === undefined ? {} : { maxDecryptedBytes }),
    ...(maxEncryptedBytes === undefined ? {} : { maxEncryptedBytes }),
    ...(maxSpinCount === undefined ? {} : { maxSpinCount }),
  });
  return createDocxDocumentSession(filePath, decrypted, { ...rest, cryptography, encryptedSource: true, encryptedDigest:sha256Hex(input), sourceByteLength: input.length });
}

export function inspectDocxContainer(input: Uint8Array) {
  const compound = inspectOfficeCompoundContainer(input);
  if (!compound) return Object.freeze({ kind: 'ooxml' });
  return Object.freeze({ kind: compound.kind, ...(compound.kind === 'encrypted' ? { method: compound.method, version: compound.version } : {}) });
}

// Original view omits inserted paragraphs and rows. Anchor their markup
// to a surviving neighbour in source order without modifying either AST.
type ReviewBranch = {id?:string;type?:string;blocks?:readonly ReviewBranch[];rows?:readonly ReviewBranch[];
  cells?:readonly ReviewBranch[];reviewMarkers?:readonly {id:string}[]};

function originalReviewAnchors(source: WordSessionSnapshot['word'], original: WordSessionSnapshot['word']) {
  const present = new Set<string>();
  const collect = (node: ReviewBranch) => {
    if (node.type === 'paragraph' && node.id !== undefined) present.add(node.id);
    for (const child of node.blocks ?? node.rows ?? node.cells ?? []) collect(child);
  };
  collect(original);
  const paragraphs: string[] = [];
  const start = new Map<string,number>();
  const visit = (node:ReviewBranch) => {
    const index = paragraphs.length;
    if (node.type === 'paragraph' && node.id !== undefined) {
      paragraphs.push(node.id);
      start.set(node.id, index);
    }
    for (const marker of node.reviewMarkers ?? []) start.set(marker.id, index);
    for (const child of node.blocks ?? node.rows ?? node.cells ?? []) visit(child);
  };
  visit(source);
  const near: (string|undefined)[] = [];
  let previous:string|undefined;
  for (const [i, id] of paragraphs.entries()) {
    if (present.has(id)) previous = id;
    near[i] = previous;
  }
  const first = near.findIndex(Boolean);
  if (first > 0) near.fill(near[first], 0, first);
  const anchors: { id: string; paragraphId: string }[] = [];
  for (const change of source.revisions) {
    const pos = (change.paragraphId === undefined ? undefined : start.get(change.paragraphId)) ?? start.get(change.id);
    const paragraphId = pos !== undefined && near[pos];
    if (paragraphId) anchors.push({ id: change.id, paragraphId });
  }
  return anchors;
}

function commandLocation(command:WordDocumentEditCommand) {
  const location:Record<string,string|number> = {};
  if ('paragraphId' in command && command.paragraphId !== undefined) location.paragraphId = command.paragraphId;
  if ('tableId' in command && command.tableId !== undefined) location.tableId = command.tableId;
  if ('rowId' in command && command.rowId !== undefined) location.rowId = command.rowId;
  if ('cellId' in command && command.cellId !== undefined) location.cellId = command.cellId;
  if ('drawingId' in command && command.drawingId !== undefined) location.drawingId = command.drawingId;
  if ('sectionId' in command && command.sectionId !== undefined) location.sectionId = command.sectionId;
  if ('contentControlId' in command) location.contentControlId = command.contentControlId;
  if ('fieldId' in command && command.fieldId !== undefined) location.fieldId = command.fieldId;
  if ('noteId' in command && command.noteId !== undefined) location.noteId = command.noteId;
  if ('commentId' in command && command.commentId !== undefined) location.commentId = command.commentId;
  if ('startOffset' in command && command.startOffset !== undefined) location.startOffset = command.startOffset;
  if ('endOffset' in command && command.endOffset !== undefined) location.endOffset = command.endOffset;
  return Object.freeze(location);
}

function validateDocumentBatch(command: WordCommand<'document.batch'>) {
  if (!isList(command.commands)) throw new TypeError('Document batch commands must be an array');
  if (!command.commands.length) throw new RangeError('Document batch commands must not be empty');
  if (command.commands.length > 1_000) throw new RangeError('Document batch cannot contain more than 1,000 commands');
  for (const [index, nested] of command.commands.entries()) {
    if (!nested || typeof nested !== 'object' || isList(nested) || typeof nested.kind !== 'string') {
      throw new TypeError(`Document batch command ${index} must be an edit command object`);
    }
    if (nested.kind === 'document.batch') throw new TypeError('Nested document batches are not supported');
    if (nested.kind === 'document.removeDigitalSignatures') throw new TypeError('Digital signature removal must be an explicit standalone command');
  }
  return command.commands;
}

function partChangeResult(command: WordDocumentEditCommand, changedParts: readonly string[]) {
  return Object.freeze({
    changed: changedParts.length > 0, changedParts: Object.freeze(changedParts),
    changedNodeIds: Object.freeze([]), structuralChanges: Object.freeze([]),
    inverse: Object.freeze({ kind: 'docx.internal.restore', commandKind: command.kind }),
  });
}

function mergeChangeResults(command: WordDocumentEditCommand, results: readonly DocxChange[]): DocxChange {
  // A single text edit has no batch envelope or duplicate part/node IDs.
  // Keep the same public receipt without allocating four flattened arrays.
  const only = results[0];
  if (command.kind === 'word.editTextSelection' && only?.changed && only.changedParts.length === 1
    && only.changedNodeIds?.length === 1 && !only.diagnostics) {
    return Object.freeze({ changed: true, changedParts: only.changedParts, changedNodeIds: only.changedNodeIds,
      ...optionalField('structuralChanges', only.structuralChanges), ...optionalField('positionChanges',only.positionChanges && Object.freeze(only.positionChanges)), ...optionalField('inverse', only.inverse) });
  }
  const changed = results.filter((result) => result.changed);
  const diagnostics = results.some(r => r.diagnostics?.length)
    ? { diagnostics: Object.freeze(results.flatMap(r => r.diagnostics ?? [])) } : {};
  if (!changed.length) return Object.freeze({ changed: false, changedParts: Object.freeze([]), ...diagnostics });
  const unique = (values: Iterable<string, void, void>) => Object.freeze([...new Set(values)]);
  return Object.freeze({
    changed: true,
    ...diagnostics,
    changedParts: unique(changed.flatMap(({ changedParts = [] }) => changedParts)),
    changedNodeIds: unique(changed.flatMap(({ changedNodeIds = [] }) => changedNodeIds)),
    structuralChanges: Object.freeze(changed.flatMap(({ structuralChanges = [] }) => structuralChanges)),
    positionChanges: Object.freeze(changed.flatMap(({ positionChanges = [] }) => positionChanges)),
    ...optionalField('inverse', command.kind === 'document.batch'
      ? Object.freeze({ kind: 'document.batch', commands: Object.freeze(changed.map(({ inverse }) => inverse).reverse()) })
      : changed[0]?.inverse),
  });
}
