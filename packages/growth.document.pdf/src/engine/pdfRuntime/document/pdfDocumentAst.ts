// @ts-nocheck
import { isDeepStrictEqual } from 'node:util';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { applyPdfMutationToDocumentModel, parsePdfDocumentModel } from './pdfDocumentModel.js';
import { readEditedPdfContentStreams, readPdfDocumentContentStreamAst } from './pdfDocumentContentAst.js';
import { extractPdfSyntax } from './pdfDocumentHeader.js';
import { isPdfStream, objectKey } from '../syntax/pdfValues.js';

export { createPdfAuthoredContentStreamAst, readPdfDocumentContentStreamAst, replacePdfContentStreamAstNodes } from './pdfDocumentContentAst.js';
export { compilePdfDocumentAst, materializePdfDocumentAst, pdfAstCompilationChanges, serializePdfDocumentAst } from './pdfDocumentCompiler.js';

export const PDF_DOCUMENT_AST_KIND = 'pdf.document-ast';
const lineages = new WeakMap();

export function parsePdfDocumentAst(input, options: { documentId?: string; repairPageTree?: boolean; [key: string]: unknown } = {}) {
  const { documentId, repairPageTree, ...parserOptions } = options;
  return createPdfDocumentAst(parsePdfDocumentModel(Buffer.from(input), parserOptions), { documentId, repairPageTree });
}

export function createPdfDocumentAst(model, { documentId, repairPageTree = true }: {documentId?: string; repairPageTree?: boolean} = {}) {
  const pageTreeRepairs = model.getPageTree().repairs;
  const editable = repairPageTree && pageTreeRepairs.length
    ? applyPdfMutationToDocumentModel(model, { objects: pageTreeRepairs }) : model;
  if (editable !== model) editable.sourcePageTreeRepairs = pageTreeRepairs.map(repair => repair.diagnostic);
  const sourceDigest = sha256Hex(model.originalBytes);
  const ast = freezeAst({
    kind: PDF_DOCUMENT_AST_KIND,
    documentId: documentId ?? `pdf:${sourceDigest}`,
    revision: 0,
    model: editable,
    baseModel: model,
    source: Object.freeze({ format: 'pdf', digest: sourceDigest, ...extractPdfSyntax(model) }),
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
  lineages.set(ast, { lastRevision: 0 });
  return ast;
}

export function applyPdfDocumentAstMutation(ast, mutation) {
  assertPdfDocumentAst(ast);
  const replacements = new Map((mutation.objects ?? []).map(object => [refKey(object.ref), object]));
  const objects = [...replacements.values()].filter(object => !isDeepStrictEqual(ast.model.objects.get(refKey(object.ref))?.value, object.value));
  const contentStreams = (mutation.contentStreams ?? []).filter(change => readPdfAstContentStream(ast, change.ref) !== change.ast);
  const changedTrailerEntries = Object.fromEntries(Object.entries(mutation.trailerEntries ?? {})
    .filter(([key, value]) => !isDeepStrictEqual(ast.model.trailer.entries[key], value)));
  if (objects.length === 0 && contentStreams.length === 0 && Object.keys(changedTrailerEntries).length === 0) return ast;
  const model = applyPdfMutationToDocumentModel(ast.model, { objects, contentStreams, trailerEntries: changedTrailerEntries });
  const pendingObjects = new Map(ast.pendingObjects);
  const objectNodes = new Map(ast.objectNodes);
  const repairs = ast.revision === 0 ? ast.pageTreeRepairs : [];
  for (const object of [...repairs, ...objects]) {
    const key = refKey(object.ref);
    pendingObjects.set(key, object);
    objectNodes.set(key, pdfObjectNode(model, key, object.ref, object.value,
      ast.baseModel.objects.has(key) ? 'modified' : 'created'));
  }
  for (const {ref} of contentStreams) {
    const key = refKey(ref);
    const object = model.objects.get(key);
    objectNodes.set(key, pdfObjectNode(model, key, ref, object.value, ast.baseModel.objects.has(key) ? 'modified' : 'created'));
  }
  const lineage = lineages.get(ast);
  const next = freezeAst({
    ...ast,
    revision: ++lineage.lastRevision,
    model,
    objectNodes,
    pendingObjects,
    trailerEntries: Object.freeze({ ...ast.trailerEntries, ...changedTrailerEntries }),
    meta: createNodeMeta({ ...ast.meta, dirtyState: 'modified' }),
  });
  lineages.set(next, lineage);
  return next;
}

export function readPdfAstContentStream(ast, ref, { compatibilityDepth = 0 } = {}) {
  assertPdfDocumentAst(ast);
  const stream = ast.model.objects.get(refKey(ref))?.value;
  return isPdfStream(stream) ? readPdfDocumentContentStreamAst(ast.model, stream, { ref, compatibilityDepth }) : undefined;
}

export function readPdfAstOperation(ast, nodeId: string) {
  const source = /^pdf:content:(\d+):(\d+):\d+:(?:op|new):\d+$/u.exec(nodeId);
  if (!source) return undefined;
  const ref = Object.freeze({ kind: 'ref', objectNumber: Number(source[1]), generationNumber: Number(source[2]) });
  const contentAst = readPdfAstContentStream(ast, ref);
  if (!contentAst) return undefined;
  const operatorIndex = contentAst.nodes.findIndex(operation => operation.nodeId === nodeId);
  if (operatorIndex < 0) return undefined;
  return Object.freeze({ contentAst, operation: contentAst.nodes[operatorIndex], operatorIndex, ref });
}

export function assertPdfDocumentAst(ast) {
  if (!ast || ast.kind !== PDF_DOCUMENT_AST_KIND || !lineages.has(ast)) {
    throw new TypeError('PDF document AST is invalid');
  }
}

function refKey(ref) {
  return objectKey(ref.objectNumber, ref.generationNumber);
}

const frozenMaps = new WeakSet();
function readonlyMap(map) {
  if (frozenMaps.has(map)) return map;
  // Map iterators and get need the actual receiver, while mutations must never reach the snapshot.
  const snapshot = new Proxy(map, {
    get(target, key) {
      if (key === 'set' || key === 'delete' || key === 'clear') return () => { throw new TypeError('PDF AST snapshot is read-only'); };
      if (key === 'forEach') return (callback, owner) => target.forEach((value, name) => callback.call(owner, value, name, snapshot));
      if (key === 'size') return target.size;
      if (key === 'entries' || key === 'values' || key === 'keys' || key === 'has'
          || key === 'get' || key === Symbol.iterator) return target[key].bind(target);
      return Reflect.get(target, key, snapshot);
    },
  });
  frozenMaps.add(snapshot);
  return snapshot;
}

function createObjectNodes(model) {
  return new Map([...model.objects.entries()].map(([key, object]) => [
    key,
    pdfObjectNode(model, key, object, object.value, 'clean'),
  ]));
}

const immutableValues = new WeakSet();
function freezePdfStructure(value) {
  if (!value || typeof value !== 'object' || ArrayBuffer.isView(value) || immutableValues.has(value)) return value;
  immutableValues.add(value);
  for (const property of Object.values(value)) freezePdfStructure(property);
  return Object.freeze(value);
}

function pdfObjectNode(model, key, {objectNumber, generationNumber}, value, dirtyState) {
  // Raw Buffer views are storage handles used by PDF decoders. Freeze the structure around them.
  const source = freezePdfStructure(model.objectSources.get(key));
  freezePdfStructure(model.objects.get(key));
  const span = source?.syntaxSpan ?? source?.valueSpan;
  const compressed = source?.kind === 'compressed';
  const ref = Object.freeze({ kind: 'ref', objectNumber, generationNumber });
  return Object.freeze({
    ref,
    value,
    ...(source ? { source } : {}),
    meta: createNodeMeta({
      nodeId: `pdf:object:${objectNumber}:${generationNumber}`,
      sourceAnchor: {
        containerId: compressed ? `pdf:object:${source.objectStreamNumber}:${source.objectStreamGenerationNumber}` : 'pdf-file',
        locator: `${objectNumber} ${generationNumber} obj`,
        ...(span ? { sourceSpan: { start: span.startOffset, end: span.endOffset } } : {}),
      },
      dirtyState,
    }),
  });
}

function unresolvedDiagnostics(model) {
  return model.objectReferences.unresolved.map(edge => Object.freeze({
    code: 'pdf-reference.unresolved',
    severity: 'warning',
    ref: edge.to,
    path: Object.freeze([...edge.path]),
    source: edge.fromKey ? model.objectSources.get(edge.fromKey) : model.xref.revisions[0]?.startOffset,
  }));
}

function freezeAst(value) {
  return Object.freeze({
    ...value,
    objectNodes: readonlyMap(value.objectNodes),
    pendingObjects: readonlyMap(value.pendingObjects),
    contentStreams: readonlyMap(readEditedPdfContentStreams(value.model)),
    diagnostics: Object.freeze(unresolvedDiagnostics(value.model)),
    pages: Object.freeze(value.model.getPages().map((page) => {
      const objectMeta = value.objectNodes.get(refKey(page.pageRef))?.meta;
      return Object.freeze({
        ...page,
        meta: createNodeMeta({
          ...objectMeta,
          nodeId: `pdf:page:${page.pageRef.objectNumber}:${page.pageRef.generationNumber}`,
          dirtyState: objectMeta?.dirtyState ?? 'clean',
        }),
      });
    })),
  });
}
