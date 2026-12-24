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
import { itemAt } from '@mokrew/contracts/field-values';
import type { PdfDocumentMutation } from '@mokrew/document/pdf/syntax/pdfValues';
import { assertPdfDocumentAst, type PdfDocumentAst } from './pdfDocumentAst.js';
import { encodeEditedPdfContentStream } from './pdfDocumentContentAst.js';
import { applyPdfMutationToDocumentModel } from './pdfDocumentModel.js';
import { inspectReachablePdfValues, rewritePdfDocument } from './pdfFullRewrite.js';
import { createPdfIncrementalUpdate } from '@mokrew/document/pdf/document/pdfIncrementalUpdate';
import { retirePdfLinearization } from './pdfLinearization.js';
import { isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { countPdfSignatures } from '../editing/pdfSignatureEditingPolicy.js';
import type { createPdfProtectedIncrementalUpdate } from './pdfProtectedIncrementalUpdate.js';

type PdfCompileOptions = {
  mode?: 'incremental' | 'full';
  protection?: ReturnType<typeof createPdfProtectedIncrementalUpdate> | ReturnType<typeof import('../editing/pdfLegacyPageReorder.js').openPdfLegacyPageReorder>;
  preservePageTree?: boolean;
  linearized?: boolean;
  filter?: Parameters<typeof rewritePdfDocument>[1];
};

export function pdfAstCompilationChanges(ast: PdfDocumentAst) {
  assertPdfDocumentAst(ast);
  return Object.freeze({
    objects: Object.freeze([...new Set([...ast.pendingObjects.keys(), ...ast.contentStreams.keys()])]),
    contentStreams: Object.freeze([...ast.contentStreams.keys()]),
    trailerEntries: Object.freeze(Object.keys(ast.trailerEntries)),
  });
}

type WriteMode = 'incremental' | 'full';
type OutputPurpose = 'save' | 'copy' | 'remove-content' | 'sign';

/** Resolve before materializing any content streams. The writer and read-only
 * preflight use the same revision, protection and removal decisions. */
export function pdfWritePolicy(ast: PdfDocumentAst, options: { mode?: WriteMode; purpose?: OutputPurpose } = {}) {
  assertPdfDocumentAst(ast);
  const fresh = ast.baseModel.originalBytes.length === 0;
  const purpose = options.purpose ?? 'save';
  const mode = options.mode ?? (fresh || purpose === 'remove-content' ? 'full' : 'incremental');
  if (mode !== 'incremental' && mode !== 'full') throw new TypeError('Unknown PDF compile mode');
  const rewrite = mode === 'full';
  const unchanged = !ast.pendingObjects.size && !ast.contentStreams.size && !Object.keys(ast.trailerEntries).length;
  const signing = countPdfSignatures(ast.baseModel) > 0;
  const blockers: {code:string; message:string}[] = [];
  const ambiguous = ast.source.dictionaryConflicts?.find(({owner}) => rewrite || owner === 'trailer'
    || ast.pendingObjects.has(owner) || ast.contentStreams.has(owner));
  if (ambiguous && (rewrite || !unchanged)) {
    blockers.push({code:'duplicate-key', message:'PDF 字典键重复，不能重写含歧义的对象 ' + ambiguous.owner +
      '（偏移 ' + ambiguous.firstOffset + '、' + ambiguous.offset + '）。'});
  }
  if (ast.source.ending?.incompleteAt !== undefined && (rewrite || !unchanged))
    blockers.push({code:'incomplete-revision',message:'未完成的 PDF 修订不能写回。'});
  if (!rewrite && purpose === 'remove-content') blockers.push({code:'prefix-retained',message:'PDF 内容移除需要完整重写。'});
  if (!rewrite && fresh) blockers.push({code:'missing-prefix',message:'首次生成 PDF 需要完整编译'});
  if (rewrite && (signing || purpose === 'sign'))
    blockers.push({code:'signature',message:'A full rewrite cannot preserve existing PDF signatures'});
  if (rewrite && ast.model.security.encrypted)
    blockers.push({code:'encryption',message:'A protected PDF rewrite requires an explicit encryption policy'});
  return {mode, purpose, fresh, rewrite, unchanged, signing, blockers,
    strategy: !rewrite && unchanged ? 'original' : mode, preservePrefix: !rewrite};
}

function requireWriter(ast: PdfDocumentAst, mode: WriteMode | undefined, removing: boolean) {
  const policy = pdfWritePolicy(ast, {...(mode !== undefined && { mode }), purpose: removing ? 'remove-content' : 'save'});
  const first = policy.blockers[0];
  if (first) throw Object.assign(new Error(first.message), {code: first.code});
  return policy;
}

export function planPdfCompilation(ast: PdfDocumentAst, mode?: WriteMode, purpose: OutputPurpose = 'save', inventory = false) {
  const {fresh, rewrite, signing, blockers, strategy, unchanged} = pdfWritePolicy(ast, {...(mode !== undefined && { mode }), purpose});
  const edits=pdfAstCompilationChanges(ast);
  const updates=new Set(edits.objects);
  const included=new Set<string>();
  if (rewrite) {
    inspectReachablePdfValues(ast.model,included);
    for (const key of included) if (!ast.objectNodes.has(key)) {
      blockers.push({code:'unresolved-reference',message:'完整重写无法保留目标不存在的引用 '+key});
      included.delete(key);
    }
  }
  // An incremental write retains every older byte, including unreachable
  // records. Only objects explicitly put on the free list are retired.
  const writing=rewrite ? included : updates;
  const keys=inventory ? ast.objectNodes.keys() : writing;
  const freed=new Set<string>();
  if(inventory && strategy==='incremental' && !blockers.length) {
    const records=Array.from(updates,key=>{
      const node=ast.objectNodes.get(key);
      if (!node) throw new Error('Cannot compile missing PDF object '+key);
      return {ref:node.ref};
    });
    for(const ref of retirePdfLinearization(ast.baseModel,records))
      freed.add(ref.objectNumber+' '+ref.generationNumber);
  }
  const objects=Array.from(keys,key=>{
    const node=ast.objectNodes.get(key);
    if (!node) throw new Error('无法解析拟写出的 PDF 引用 ' + key);
    const disposition=blockers.length ? 'refuse' : writing.has(key) ? 'encode'
      : rewrite || freed.has(key) ? 'release' : 'reuse';
    const reason=disposition==='refuse' ? itemAt(blockers,0).code : disposition==='reuse' ? 'unchanged-prefix'
      : disposition==='release' ? (rewrite?'unreachable':'retired-linearization') : undefined;
    return {key,nodeId:node.meta.nodeId,...(inventory?{disposition}:{}),reason:reason ?? (ast.contentStreams.has(key) ? 'content-operations'
      : ast.pendingObjects.get(key)?.maintenance ?? (updates.has(key) ? node.meta.dirtyState : fresh ? 'new-file' : 'reachable-on-rewrite')),
      dependencies:(ast.model.objectReferences.incoming.get(key) ?? []).map(edge=>({from:edge.fromKey,path:[...edge.path]}))};
  }).filter(Boolean);
  return {documentId:ast.documentId,revision:ast.revision,digest:ast.source.digest,
    strategy, purpose, objects,contentStreams:edits.contentStreams,
    trailerEntries:edits.trailerEntries,sourceBytes:ast.baseModel.originalBytes.length,
    preservePrefix:!rewrite, requiresXref:rewrite || !unchanged,
    previousXref:rewrite || unchanged ? undefined : ast.baseModel.xref.revisions[0]?.startOffset,
    signing,protected:ast.model.security.encrypted,blockers,canCompile:!blockers.length,
    repairs:{xref:ast.source.crossReferenceRepairs,pages:ast.source.pageTreeRepairs},
    invalidatesLinearization:!!ast.source.linearization && (rewrite || !unchanged)};
}

function encodedContentObjects(ast: PdfDocumentAst) {
  const objects: PdfDocumentMutation['objects'][number][] = [];
  for (const [key, contentAst] of ast.contentStreams) {
    const source = ast.model.objects.get(key)?.value;
    if (!contentAst.ref || !isPdfStream(source)) throw new Error(`Cannot compile missing PDF content stream ${key}`);
    const { Length, Filter, DecodeParms, DP, F, FFilter, FDecodeParms, DL, ...preserved } = source.dict.entries;
    objects.push({ ref: contentAst.ref, value: {
      kind: 'stream', dict: { kind: 'dict', entries: preserved }, data: encodeEditedPdfContentStream(contentAst),
    } });
  }
  return objects;
}

export function materializePdfDocumentAst(ast: PdfDocumentAst) {
  assertPdfDocumentAst(ast);
  const encoded = encodedContentObjects(ast);
  return encoded.length ? applyPdfMutationToDocumentModel(ast.model, { objects: encoded }, { retainContentLineage: false }) : ast.model;
}

// A full-copy filter can depend on object identity (for example Filespec / EF).
// Build it from the very same materialization that will be visited by the writer.
export function compilePdfFullCopy<Report extends object>(ast: PdfDocumentAst, prepare: (model:typeof ast.model) => {
  filter?: PdfCompileOptions['filter']; report: Report;
}, preservePageTree = false, linearized = false) {
  requireWriter(ast, 'full', false);
  const model = materializePdfDocumentAst(ast);
  const {filter,report} = prepare(model);
  if (!filter && ast.model.objectReferences.unresolved.length) {
    const missing=planPdfCompilation(ast,'full').blockers.find(b=>b.code==='unresolved-reference');
    if (missing) throw new Error(missing.message);
  }
  return { ...report, ...rewritePdfDocument(model, filter, { preservePageTree, linearized }) };
}

export function compilePdfDocumentAst(ast: PdfDocumentAst, { mode, protection, filter, preservePageTree = true, linearized = false }: PdfCompileOptions = {}) {
  // An unspecified v1 mode with a removal filter must still fail closed.
  const requested = mode ?? (ast.baseModel.originalBytes.length === 0 ? 'full' : 'incremental');
  if(linearized && requested!=='full')throw new TypeError('Linearized PDF requires full compilation');
  const policy = requireWriter(ast, requested, !!filter);
  mode = policy.mode;
  if (mode === 'full') {
    if (protection) throw new Error('A protected PDF rewrite requires an explicit encryption policy');
    return compilePdfFullCopy(ast, () => ({filter, report:{}}), linearized ? false : preservePageTree, linearized).bytes;
  }
  const trailerEntries = ast.trailerEntries;
  if (policy.strategy === 'original') return Buffer.from(ast.baseModel.originalBytes);
  const encoded = encodedContentObjects(ast);
  const model = encoded.length ? applyPdfMutationToDocumentModel(ast.model, { objects: encoded }, { retainContentLineage: false }) : ast.model;
  const objects = new Map(ast.pendingObjects);
  for (const object of encoded) objects.set(`${object.ref.objectNumber} ${object.ref.generationNumber}`, object);
  const records = [...objects.values()];
  return createPdfIncrementalUpdate(ast.baseModel, {
    objects: records,
    freedObjects: retirePdfLinearization(ast.baseModel, records),
    ...(Object.keys(trailerEntries).length ? { trailerEntries } : {}),
  }, protection, model);
}

export function serializePdfDocumentAst(ast: PdfDocumentAst, protection?: PdfCompileOptions['protection']) {
  return compilePdfDocumentAst(ast, { protection });
}
