// @ts-nocheck
import { countPdfSignatures } from '../editing/pdfSignatureEditingPolicy.js';
import { PdfParseBudget } from '@mokrew/document/pdf/document/pdfParseBudget';
import { randomUUID } from 'node:crypto';
import { isDeepStrictEqual } from 'node:util';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { applyPdfMutationToDocumentModel, createAuthoredPdfModel, parsePdfDocumentModel } from './pdfDocumentModel.js';
import { capturePdfContentHistory, createPdfPageContentSequence, readEditedPdfContentStreams, readPdfDocumentContentStreamAst } from './pdfDocumentContentAst.js';
import { extractPdfSyntax } from './pdfDocumentHeader.js';
import { isPdfRef, isPdfStream, markPdfStreamDataFrozen, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { recoverPdfPageTree } from '@mokrew/document/pdf/document/pdfPageTree';

export { createPdfAuthoredContentStreamAst, readPdfDocumentContentStreamAst, replacePdfContentStreamAstNodes } from './pdfDocumentContentAst.js';
export { compilePdfDocumentAst, materializePdfDocumentAst, pdfAstCompilationChanges, serializePdfDocumentAst } from './pdfDocumentCompiler.js';

export const PDF_DOCUMENT_AST_KIND = 'pdf.document-ast';
const lineages = new WeakMap();
const touchedObjects = new WeakMap();

export function createAuthoredPdfAst(objects, root, info?: { kind:string; objectNumber:number; generationNumber:number }) {
  const model = createAuthoredPdfModel(objects, root, info);
  return createPdfDocumentAst(model, { documentId: 'pdf:new:' + randomUUID(), repairPageTree: false });
}

export function parsePdfDocumentAst(input, options: { documentId?: string; repairPageTree?: boolean; strictPageTree?: boolean; [key: string]: unknown } = {}) {
  const { documentId, repairPageTree, strictPageTree, ...parserOptions } = options;
  const parseBudget = new PdfParseBudget(input.byteLength ?? input.length, options);
  const model = parsePdfDocumentModel(Buffer.from(input), { ...parserOptions, parseBudget });
  parseBudget.check('page-tree','Root');
  if (strictPageTree) model.pageTree = recoverPdfPageTree(model.objects, model.catalog, true);
  const ast = createPdfDocumentAst(model, { documentId, repairPageTree });
  parseBudget.check('ast','Root');
  return ast;
}

function pageTreeRepairObjects(model) {
  return model.getPageTree().repairs.flatMap(repair=>{
    const {ref,value,diagnostic}=repair;
    const original=model.resolve(ref);
    const kids=original.entries.Kids;
    if (!diagnostic.omitted.length || !isPdfRef(kids)) return [repair];
    // Preserve an unshared indirect Kids array. Replacing only its owner
    // would leave an obsolete incoming edge that blocks subsequent editing.
    const owners=model.objectReferences.incoming.get(refKey(kids)) ?? [];
    if (owners.length!==1 || owners[0].fromKey!==refKey(ref) || owners[0].path.join('/')!=='Kids') return [repair];
    const changes=[{ref:kids,value:value.entries.Kids,diagnostic}];
    if (diagnostic.declaredCount!==diagnostic.recoveredCount)
      changes.push({ref,value:{kind:'dict',entries:{...original.entries,Count:diagnostic.recoveredCount}},diagnostic});
    return changes;
  });
}

export function createPdfDocumentAst(model, { documentId, repairPageTree = true }: {documentId?: string; repairPageTree?: boolean} = {}) {
  const pageTreeRepairs = model.getPageTree().repairs;
  const repairObjects = pageTreeRepairs.length ? pageTreeRepairObjects(model) : pageTreeRepairs;
  const editable = repairPageTree && pageTreeRepairs.length
    ? applyPdfMutationToDocumentModel(model, { objects: repairObjects }) : model;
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
    ...(repairObjects.length ? {repairObjects:freezePdfStructure(repairObjects)} : {}),
    pendingObjects: new Map(),
    trailerEntries: Object.freeze({}),
    meta: createNodeMeta({
      nodeId: 'pdf:document',
      sourceAnchor: { containerId: 'pdf-file', locator: 'trailer:/Root' },
      dirtyState: 'clean',
    }),
  });
  lineages.set(ast, { lastRevision: 0 });
  touchedObjects.set(ast,new Set());
  return ast;
}

// An omitted resource dictionary is interpreted as empty at read time.
// Materialize that same default on the first real edit, as an inherited
// dictionary. Do not rewrite individual pages, override named resources,
// touch signed revisions or make an unchanged document dirty.
function missingPageResources(ast, replacements) {
  const {model}=ast;
  if (ast.revision || model.security.encrypted || !model.originalBytes.length || ast.pageTreeRepairs.length) return;
  const ref=model.catalog?.entries.Pages;
  if (ref?.kind!=='ref' || replacements.has(refKey(ref))) return;
  const root=model.resolve(ref);
  if (root?.kind!=='dict' || Object.hasOwn(root.entries,'Resources')) return;
  const affected=model.getPages().filter(page=>page.inheritance.attributes.Resources.objectType==='default');
  if (!affected.length || countPdfSignatures(model)>0) return;
  // A malformed explicit dictionary or dangling reference is a separate
  // recovery decision. Never conceal it with an inherited value.
  if (affected.some(page=>Object.hasOwn(page.dict.entries,'Resources') ||
      page.inheritance.ancestors.some(parent=>Object.hasOwn(model.resolve(parent).entries,'Resources')))) return;
  return {ref,value:{kind:'dict',entries:{...root.entries,Resources:{kind:'dict',entries:{}}}},
    maintenance:'supply-inherited-empty-resources'};
}

export function applyPdfDocumentAstMutation(ast, mutation) {
  assertPdfDocumentAst(ast);
  const replacements = new Map((mutation.objects ?? []).map(object => [refKey(object.ref), object]));
  const objects = [...replacements.values()].filter(object => !isDeepStrictEqual(ast.model.objects.get(refKey(object.ref))?.value, object.value));
  const contentStreams = (mutation.contentStreams ?? []).filter(change => readPdfAstContentStream(ast, change.ref) !== change.ast);
  const changedTrailerEntries = Object.fromEntries(Object.entries(mutation.trailerEntries ?? {})
    .filter(([key, value]) => !isDeepStrictEqual(ast.model.trailer.entries[key], value)));
  if (objects.length === 0 && contentStreams.length === 0 && Object.keys(changedTrailerEntries).length === 0) return ast;
  const resources=missingPageResources(ast,replacements);
  if (resources) objects.push(resources);
  const model = applyPdfMutationToDocumentModel(ast.model, { objects, contentStreams, trailerEntries: changedTrailerEntries },
    {shareFrozenIndex:true});
  const pendingObjects = new Map(ast.pendingObjects);
  const objectNodes = new Map(ast.objectNodes);
  const repairs = ast.revision === 0 ? ast.repairObjects ?? [] : [];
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
  const keys = new Set(touchedObjects.get(ast));
  for (const change of [...repairs,...objects,...contentStreams]) keys.add(refKey(change.ref));
  const next = freezeAst({
    ...ast,
    revision: ++lineage.lastRevision,
    model,
    objectNodes,
    pendingObjects,
    trailerEntries: Object.freeze({ ...ast.trailerEntries, ...changedTrailerEntries }),
    meta: createNodeMeta({ ...ast.meta, dirtyState: 'modified' }),
  }, model.pageTree===ast.model.pageTree && !repairs.length ? ast.pages : undefined);
  lineages.set(next, lineage);
  touchedObjects.set(next,keys);
  return next;
}

export function readPdfAstContentStream(ast, ref, { compatibilityDepth = 0 } = {}) {
  assertPdfDocumentAst(ast);
  const stream = ast.model.objects.get(refKey(ref))?.value;
  return isPdfStream(stream) ? readPdfDocumentContentStreamAst(ast.model, stream, { ref, compatibilityDepth }) : undefined;
}

export function readPdfPageContentMember(ast,pageNumber:number,streamIndex:number,signal?:Pick<AbortSignal,'throwIfAborted'>) {
  assertPdfDocumentAst(ast);
  const page=ast.pages[pageNumber-1];
  if(!page)return;
  const raw=page.dict.entries.Contents;
  const resolved=ast.model.resolve(raw);
  const refs=Array.isArray(resolved)?resolved:[raw];
  if(streamIndex<0 || streamIndex>=refs.length)return;
  const member=(index,compatibilityDepth=0)=>{
    signal?.throwIfAborted();
    return isPdfRef(refs[index]) ? readPdfAstContentStream(ast,refs[index],{compatibilityDepth}) : undefined;
  };
  const next=createPdfPageContentSequence(pageNumber,member);
  let depth=0;
  for(let index=0;index<=streamIndex;index++) {
    const stream=member(index,depth);
    if(!stream)return;
    const view=next(stream,index,depth,refs[index]);
    if(index===streamIndex)return view;
    if(view.opaque)throw new Error('无法确定前置内容流的兼容范围');
    depth=view.compatibilityDepth;
  }
}

export function readPdfAstOperation(ast, nodeId: string,signal?:Pick<AbortSignal,'throwIfAborted'>) {
  const source = /^pdf:content:(\d+):(\d+):\d+:(?:page:(\d+):(\d+):)?(?:op|new):\d+$/u.exec(nodeId);
  if (!source) return undefined;
  const ref = Object.freeze({ kind: 'ref', objectNumber: Number(source[1]), generationNumber: Number(source[2]) });
  const contentAst = source[3]===undefined ? readPdfAstContentStream(ast,ref)
    : readPdfPageContentMember(ast,Number(source[3]),Number(source[4]),signal);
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
const frozenMapCopies = new WeakMap();
function readonlyMap(map) {
  if (frozenMaps.has(map)) return map;
  if (frozenMapCopies.has(map)) return frozenMapCopies.get(map);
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
  frozenMapCopies.set(map,snapshot);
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
  if (value instanceof Map) {
    if (frozenMaps.has(value)) return value;
    for (const entry of value.values()) freezePdfStructure(entry);
    return readonlyMap(value);
  }
  for (const key of Object.keys(value)) {
    const descriptor=Object.getOwnPropertyDescriptor(value,key);
    if (!descriptor || !('value' in descriptor)) continue;
    const property=descriptor.value;
    if (Buffer.isBuffer(property) && descriptor.configurable) {
      // Node cannot freeze a non-empty typed array. Own the original once and
      // return detached bytes to callers. Revisions reuse these accessors.
      const bytes=Buffer.from(property);
      Object.defineProperty(value,key,{enumerable:true,get:()=>Buffer.from(bytes)});
      if (value.kind==='stream' && key==='data') markPdfStreamDataFrozen(value);
    } else if (property instanceof Map && descriptor.writable) {
      freezePdfStructure(property);
      value[key]=readonlyMap(property);
    } else if (property && typeof property==='object') freezePdfStructure(property);
  }
  return Object.freeze(value);
}

function pdfObjectNode(model, key, {objectNumber, generationNumber}, value, dirtyState) {
  // Both the native graph and the node index refer to the same frozen object.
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
    ...(edge.from ? {ownerRef:edge.from} : {}),
    path: Object.freeze([...edge.path]),
    source: edge.fromKey ? model.objectSources.get(edge.fromKey) : model.xref.revisions[0]?.startOffset,
  }));
}

function syntaxDiagnostics(source) {
  return [
    ...(source.crossReferenceRepairs ?? []).map(detail=>Object.freeze({severity:'warning',code:'pdf-xref.recovered',detail})),
    ...(source.pageTreeRepairs ?? []).map(detail=>Object.freeze({severity:'warning',code:'pdf-pages.recovered',detail})),
    ...(source.ending?.incompleteAt!==undefined ? [Object.freeze({severity:'error',code:'pdf-xref.incomplete-revision',
      offset:source.ending.incompleteAt,message:'最后一个完整修订后仍有未确认的数据，只允许检查已解析的修订。'})] : []),
  ];
}

function freezeAst(value, sharedPages = undefined) {
  // Resolve the lazy page tree before sealing the graph. Revisions can reuse
  // immutable indexes while retaining separate content programs.
  value.model.getPageTree();
  freezePdfStructure(value.baseModel);
  freezePdfStructure(value.model);
  freezePdfStructure(value.trailerEntries);
  freezePdfStructure(value.source);
  for (const entry of value.pendingObjects.values()) freezePdfStructure(entry);
  return Object.freeze({
    ...value,
    objectNodes: readonlyMap(value.objectNodes),
    pendingObjects: readonlyMap(value.pendingObjects),
    contentStreams: readonlyMap(readEditedPdfContentStreams(value.model)),
    diagnostics: Object.freeze([...syntaxDiagnostics(value.source),...unresolvedDiagnostics(value.model)]),
    pages: sharedPages ?? Object.freeze(value.model.getPages().map((page) => {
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

const historyCheckpoints = new WeakMap();

// A live reader keeps the exact AST. Once collected, reconstruct only the
// derived maps from immutable changed nodes and the same base document.
export function pdfAstHistoryCheckpoint(initial, current) {
  assertPdfDocumentAst(initial);
  assertPdfDocumentAst(current);
  const lineage = lineages.get(current);
  if (initial.revision !== 0 || lineage !== lineages.get(initial)) throw new Error('PDF 历史不属于当前文档');
  if (current === initial) return () => initial;
  const existing = historyCheckpoints.get(current);
  if (existing) return existing;
  const { revision, meta, pendingObjects, trailerEntries } = current;
  const nodes = new Map();
  const keys = touchedObjects.get(current);
  for (const key of keys) {
    const node=current.objectNodes.get(key);
    if (node && node !== initial.objectNodes.get(key)) nodes.set(key,node);
  }
  const attach = capturePdfContentHistory(current.model);
  let weak = new WeakRef(current);
  function restore() {
    const active = weak.deref();
    if (active) return active;
    const model = applyPdfMutationToDocumentModel(initial.model, {
      objects: [...pendingObjects.values()], trailerEntries,
    }, { retainContentLineage: false, shareFrozenIndex:true });
    attach(model);
    const objectNodes = new Map(initial.objectNodes);
    for (const [key, node] of nodes) objectNodes.set(key, node);
    const snapshot = freezeAst({
      ...initial, revision, meta, model, objectNodes, pendingObjects, trailerEntries,
    },model.pageTree===initial.model.pageTree ? initial.pages : undefined);
    lineages.set(snapshot,lineage);
    touchedObjects.set(snapshot,keys);
    historyCheckpoints.set(snapshot,restore);
    weak = new WeakRef(snapshot);
    return snapshot;
  }
  historyCheckpoints.set(current,restore);
  return restore;
}
