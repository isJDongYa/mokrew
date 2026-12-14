// @ts-nocheck
import { assertPdfDocumentAst } from './pdfDocumentAst.js';
import { encodeEditedPdfContentStream } from './pdfDocumentContentAst.js';
import { applyPdfMutationToDocumentModel } from './pdfDocumentModel.js';
import { inspectReachablePdfValues, rewritePdfDocument } from './pdfFullRewrite.js';
import { createPdfIncrementalUpdate } from './pdfIncrementalUpdate.js';
import { retirePdfLinearization } from './pdfLinearization.js';
import { isPdfStream } from '../syntax/pdfValues.js';
import { countPdfSignatures } from '../editing/pdfSignatureEditingPolicy.js';
import type { createPdfProtectedIncrementalUpdate } from './pdfProtectedIncrementalUpdate.js';

type PdfCompileOptions = {
  mode?: 'incremental' | 'full';
  protection?: ReturnType<typeof createPdfProtectedIncrementalUpdate>;
  preservePageTree?: boolean;
  filter?: Parameters<typeof rewritePdfDocument>[1];
};

export function pdfAstCompilationChanges(ast) {
  assertPdfDocumentAst(ast);
  return Object.freeze({
    objects: Object.freeze([...new Set([...ast.pendingObjects.keys(), ...ast.contentStreams.keys()])]),
    contentStreams: Object.freeze([...ast.contentStreams.keys()]),
    trailerEntries: Object.freeze(Object.keys(ast.trailerEntries)),
  });
}

export function planPdfCompilation(ast, mode?:'incremental'|'full') {
  assertPdfDocumentAst(ast);
  const fresh=ast.baseModel.originalBytes.length===0;
  const strategy=mode ?? (fresh?'full':'incremental');
  if (fresh && strategy==='incremental') throw new Error('首次生成 PDF 需要完整编译');
  const edits=pdfAstCompilationChanges(ast);
  const unchanged=!edits.objects.length && !edits.trailerEntries.length;
  const rewrite=strategy==='full';
  const signing=countPdfSignatures(ast.baseModel)>0;
  const blockers=[];
  if (ast.source.ending?.incompleteAt!==undefined && (rewrite || !unchanged)) {
    blockers.push({code:'incomplete-revision',message:'文件末尾有未确认的修订，禁止写回。'});
  }
  if (rewrite && signing) blockers.push({code:'signature',message:'完整重写不能保留原签名，请选择兼容的增量操作。'});
  if (rewrite && ast.model.security.encrypted) blockers.push({code:'encryption',message:'完整重写需要明确的加密输出策略。'});
  const updates=new Set(edits.objects);
  const included=new Set<string>();
  if (rewrite) {
    inspectReachablePdfValues(ast.model,included);
    for (const key of included) if (!ast.objectNodes.has(key)) {
      blockers.push({code:'unresolved-reference',message:'完整重写无法保留目标不存在的引用 '+key});
      included.delete(key);
    }
  }
  const keys=rewrite ? included : updates;
  const objects=Array.from(keys,key=>{
    const node=ast.objectNodes.get(key);
    if (!node) throw new Error('无法解析拟写出的 PDF 引用 ' + key);
    return {key,nodeId:node.meta.nodeId,reason:ast.contentStreams.has(key) ? 'content-operations'
      : ast.pendingObjects.get(key)?.maintenance ?? (updates.has(key) ? node.meta.dirtyState : fresh ? 'new-file' : 'reachable-on-rewrite'),
      dependencies:(ast.model.objectReferences.incoming.get(key) ?? []).map(edge=>({from:edge.fromKey,path:[...edge.path]}))};
  }).filter(Boolean);
  return {documentId:ast.documentId,revision:ast.revision,digest:ast.source.digest,
    strategy:!rewrite && unchanged?'original':strategy,objects,contentStreams:edits.contentStreams,
    trailerEntries:edits.trailerEntries,sourceBytes:ast.baseModel.originalBytes.length,
    preservePrefix:!rewrite, requiresXref:rewrite || !unchanged,
    previousXref:rewrite || unchanged ? undefined : ast.baseModel.xref.revisions[0]?.startOffset,
    signing,protected:ast.model.security.encrypted,blockers,canCompile:!blockers.length,
    repairs:{xref:ast.source.crossReferenceRepairs,pages:ast.source.pageTreeRepairs},
    invalidatesLinearization:!!ast.source.linearization && (rewrite || !unchanged)};
}

function encodedContentObjects(ast) {
  const objects = [];
  for (const [key, contentAst] of ast.contentStreams) {
    const source = ast.model.objects.get(key)?.value;
    if (!isPdfStream(source)) throw new Error(`Cannot compile missing PDF content stream ${key}`);
    const { Length, Filter, DecodeParms, DP, F, FFilter, FDecodeParms, DL, ...preserved } = source.dict.entries;
    objects.push({ ref: contentAst.ref, value: {
      kind: 'stream', dict: { kind: 'dict', entries: preserved }, data: encodeEditedPdfContentStream(contentAst),
    } });
  }
  return objects;
}

export function materializePdfDocumentAst(ast) {
  assertPdfDocumentAst(ast);
  const encoded = encodedContentObjects(ast);
  return encoded.length ? applyPdfMutationToDocumentModel(ast.model, { objects: encoded }, { retainContentLineage: false }) : ast.model;
}

// A full-copy filter can depend on object identity (for example Filespec / EF).
// Build it from the very same materialization that will be visited by the writer.
export function compilePdfFullCopy(ast, prepare: (model:typeof ast.model) => {
  filter?: PdfCompileOptions['filter']; report?: Record<string,unknown>;
}, preservePageTree = false) {
  assertPdfDocumentAst(ast);
  if (ast.source.ending?.incompleteAt!==undefined) throw new Error('未完成的 PDF 修订不能写回。');
  if (ast.model.security.encrypted) throw new Error('A protected PDF rewrite requires an explicit encryption policy');
  if (countPdfSignatures(ast.baseModel)) throw new Error('A full rewrite cannot preserve existing PDF signatures');
  const model = materializePdfDocumentAst(ast);
  const {filter,report} = prepare(model);
  if (!filter && ast.model.objectReferences.unresolved.length) {
    const missing=planPdfCompilation(ast,'full').blockers.find(b=>b.code==='unresolved-reference');
    if (missing) throw new Error(missing.message);
  }
  return { ...report, ...rewritePdfDocument(model, filter, { preservePageTree }) };
}

export function compilePdfDocumentAst(ast, { mode, protection, filter, preservePageTree = true }: PdfCompileOptions = {}) {
  assertPdfDocumentAst(ast);
  const first = ast.baseModel.originalBytes.length === 0;
  mode ??= first ? 'full' : 'incremental';
  if (ast.source.ending?.incompleteAt!==undefined && (mode==='full' || ast.pendingObjects.size ||
      ast.contentStreams.size || Object.keys(ast.trailerEntries).length)) throw new Error('未完成的 PDF 修订不能写回。');
  if (filter && mode !== 'full') throw new Error('PDF 内容移除需要完整重写。');
  if (first && mode !== 'full') throw new Error('首次生成 PDF 需要完整编译');
  if (mode !== 'incremental' && mode !== 'full') throw new TypeError('Unknown PDF compile mode');
  if (mode === 'full') {
    if (protection) throw new Error('A protected PDF rewrite requires an explicit encryption policy');
    return compilePdfFullCopy(ast, () => ({filter}), preservePageTree).bytes;
  }
  const trailerEntries = ast.trailerEntries;
  if (mode === 'incremental' && ast.pendingObjects.size === 0 && ast.contentStreams.size === 0
      && Object.keys(trailerEntries).length === 0) return Buffer.from(ast.baseModel.originalBytes);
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

export function serializePdfDocumentAst(ast, protection?: PdfCompileOptions['protection']) {
  return compilePdfDocumentAst(ast, { protection });
}
