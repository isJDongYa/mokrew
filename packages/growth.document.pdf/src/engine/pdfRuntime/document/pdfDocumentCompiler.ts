// @ts-nocheck
import { assertPdfDocumentAst } from './pdfDocumentAst.js';
import { encodeEditedPdfContentStream } from './pdfDocumentContentAst.js';
import { applyPdfMutationToDocumentModel } from './pdfDocumentModel.js';
import { rewritePdfDocument } from './pdfFullRewrite.js';
import { createPdfIncrementalUpdate } from './pdfIncrementalUpdate.js';
import { retirePdfLinearization } from './pdfLinearization.js';
import { isPdfStream } from '../syntax/pdfValues.js';
import { countPdfSignatures } from '../editing/pdfSignatureEditingPolicy.js';
import type { createPdfProtectedIncrementalUpdate } from './pdfProtectedIncrementalUpdate.js';

type PdfCompileOptions = {
  mode?: 'incremental' | 'full';
  protection?: ReturnType<typeof createPdfProtectedIncrementalUpdate>;
  preservePageTree?: boolean;
};

export function pdfAstCompilationChanges(ast) {
  assertPdfDocumentAst(ast);
  return Object.freeze({
    objects: Object.freeze([...new Set([...ast.pendingObjects.keys(), ...ast.contentStreams.keys()])]),
    contentStreams: Object.freeze([...ast.contentStreams.keys()]),
    trailerEntries: Object.freeze(Object.keys(ast.trailerEntries)),
  });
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

export function compilePdfDocumentAst(ast, { mode = 'incremental', protection, preservePageTree = true }: PdfCompileOptions = {}) {
  assertPdfDocumentAst(ast);
  if (mode !== 'incremental' && mode !== 'full') throw new TypeError('Unknown PDF compile mode');
  if (mode === 'full') {
    if (protection || ast.model.security.encrypted) throw new Error('A protected PDF rewrite requires an explicit encryption policy');
    if (countPdfSignatures(ast.baseModel)) throw new Error('A full rewrite cannot preserve existing PDF signatures');
  }
  const trailerEntries = ast.trailerEntries;
  if (mode === 'incremental' && ast.pendingObjects.size === 0 && ast.contentStreams.size === 0
      && Object.keys(trailerEntries).length === 0) return Buffer.from(ast.baseModel.originalBytes);
  const encoded = encodedContentObjects(ast);
  const model = encoded.length ? applyPdfMutationToDocumentModel(ast.model, { objects: encoded }, { retainContentLineage: false }) : ast.model;
  if (mode === 'full') return rewritePdfDocument(model, undefined, { preservePageTree }).bytes;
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
