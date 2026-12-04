// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/document/pdfDocumentAst.mjs
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { createPdfIncrementalUpdate } from './pdfIncrementalUpdate.js';
import { applyPdfMutationToDocumentModel } from './pdfDocumentModel.js';
import { retirePdfLinearization } from './pdfLinearization.js';
import { objectKey } from '../syntax/pdfValues.js';
import type { createPdfProtectedIncrementalUpdate } from './pdfProtectedIncrementalUpdate.js';

export const PDF_DOCUMENT_AST_KIND = 'pdf.document-ast';

export function createPdfDocumentAst(model) {
  const pageTreeRepairs = model.getPageTree().repairs;
  const editable = pageTreeRepairs.length ? applyPdfMutationToDocumentModel(model, { objects: pageTreeRepairs }) : model;
  if (pageTreeRepairs.length) editable.sourcePageTreeRepairs = pageTreeRepairs.map(repair => repair.diagnostic);
  return freezeAst({
    kind: PDF_DOCUMENT_AST_KIND,
    model: editable,
    baseModel: model,
    objectNodes: createObjectNodes(editable),
    pageTreeRepairs,
    pendingObjects: new Map(),
    trailerEntries: Object.freeze({}),
    meta: createNodeMeta({
      nodeId: 'pdf:document',
      sourceAnchor: { containerId: 'pdf-file', locator: 'trailer:/Root' },
      dirtyState: 'clean',
    }),
  });
}

export function applyPdfDocumentAstMutation(ast, mutation) {
  assertPdfDocumentAst(ast);
  const pendingObjects = new Map(ast.pendingObjects);
  const objectNodes = new Map(ast.objectNodes);
  const repairedObjects = ast.pendingObjects.size === 0 ? ast.pageTreeRepairs : [];
  for (const object of [...repairedObjects, ...(mutation.objects ?? [])]) {
    const key = objectKey(object.ref.objectNumber, object.ref.generationNumber);
    pendingObjects.set(key, object);
    objectNodes.set(key, pdfObjectNode(object.ref.objectNumber, object.ref.generationNumber, object.value, 'modified'));
  }
  const trailerEntries = Object.freeze({ ...ast.trailerEntries, ...(mutation.trailerEntries ?? {}) });
  const model = applyPdfMutationToDocumentModel(ast.model, mutation);
  return freezeAst({
    ...ast,
    model,
    objectNodes,
    pendingObjects,
    trailerEntries,
    meta: createNodeMeta({ ...ast.meta, dirtyState: 'modified' }),
  });
}

export function serializePdfDocumentAst(ast, protection?: ReturnType<typeof createPdfProtectedIncrementalUpdate>) {
  assertPdfDocumentAst(ast);
  if (ast.pendingObjects.size === 0 && Object.keys(ast.trailerEntries).length === 0) {
    return Buffer.from(ast.baseModel.originalBytes);
  }
  const objects = [...ast.pendingObjects.values()];
  return createPdfIncrementalUpdate(ast.baseModel, {
    objects,
    freedObjects: retirePdfLinearization(ast.baseModel, objects),
    ...(Object.keys(ast.trailerEntries).length === 0 ? {} : { trailerEntries: ast.trailerEntries }),
  }, protection, ast.model);
}

export function assertPdfDocumentAst(ast) {
  if (!ast || ast.kind !== PDF_DOCUMENT_AST_KIND || !ast.model
    || !(ast.objectNodes instanceof Map) || !(ast.pendingObjects instanceof Map)) {
    throw new TypeError('PDF document AST is invalid');
  }
}

function createObjectNodes(model) {
  return new Map([...model.objects.entries()].map(([key, object]) => [
    key,
    pdfObjectNode(object.objectNumber, object.generationNumber, object.value, 'clean'),
  ]));
}

function pdfObjectNode(objectNumber, generationNumber, value, dirtyState) {
  return Object.freeze({
    ref: Object.freeze({ objectNumber, generationNumber }),
    value,
    meta: createNodeMeta({
      nodeId: `pdf:object:${objectNumber}:${generationNumber}`,
      sourceAnchor: {
        containerId: 'pdf-file',
        locator: `${objectNumber} ${generationNumber} obj`,
      },
      dirtyState,
    }),
  });
}

function freezeAst(value) {
  return Object.freeze({
    ...value,
    pages: Object.freeze(value.model.getPages().map((page) => {
      const objectMeta = page.pageRef
        ? value.objectNodes.get(objectKey(page.pageRef.objectNumber, page.pageRef.generationNumber))?.meta
        : undefined;
      return Object.freeze({
        ...page,
        meta: createNodeMeta({
          nodeId: `pdf:page:${page.pageRef?.objectNumber ?? 'direct'}`,
          sourceAnchor: {
            containerId: 'pdf-file',
            locator: page.pageRef
              ? `${page.pageRef.objectNumber} ${page.pageRef.generationNumber} obj`
              : 'direct-page',
          },
          dirtyState: objectMeta?.dirtyState ?? 'clean',
        }),
      });
    })),
  });
}
