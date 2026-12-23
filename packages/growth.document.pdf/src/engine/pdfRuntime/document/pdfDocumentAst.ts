import type { ParsedPdfPage, PdfDictValue, PdfDocumentMutation, PdfPageModel, PdfRefValue, PdfStreamValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { checkPdfBatesChanges } from './pdfPaginationArtifact.js';
import { checkPdfPrintResources, type PdfPrintResource } from './pdfPrintResourceFields.js';
import { checkPdfImageFields } from '../image/pdfImageFields.js';
import { checkPdfFontFields } from '../font/pdfFontFields.js';
import { checkPdfFormConstraints } from './pdfFormConstraints.js';
import { checkPdfPageFields } from './pdfPageFields.js';
import { inspectPdfContainerFields } from './pdfContainerFields.js';
import { checkPdfFieldPublication, restrictedPdfFields } from './pdfRestrictedFields.js';
import { catalogFieldDiagnostics, validatePdfAstFields, type PdfFieldRule } from './pdfAstFields.js';
import { maxPdfObjectNumber } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import { countPdfSignatures } from '../editing/pdfSignatureEditingPolicy.js';
import { PdfParseBudget } from '@mokrew/document/pdf/document/pdfParseBudget';
import { randomUUID } from 'node:crypto';
import { isDeepStrictEqual } from 'node:util';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { applyPdfMutationToDocumentModel, createAuthoredPdfModel, parsePdfDocumentModel } from './pdfDocumentModel.js';
import { capturePdfContentHistory, createPdfPageContentSequence, readEditedPdfContentStreams, readPdfDocumentContentStreamAst } from './pdfDocumentContentAst.js';
import { extractPdfSyntax } from './pdfDocumentHeader.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { isPdfRef, isPdfStream, markPdfStreamDataFrozen, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { recoverPdfPageTree } from '@mokrew/document/pdf/document/pdfPageTree';

export { createPdfAuthoredContentStreamAst, readPdfDocumentContentStreamAst, replacePdfContentStreamAstNodes } from './pdfDocumentContentAst.js';
export { compilePdfDocumentAst, materializePdfDocumentAst, pdfAstCompilationChanges, serializePdfDocumentAst } from './pdfDocumentCompiler.js';

export const PDF_DOCUMENT_AST_KIND = 'pdf.document-ast';
const lineages = new WeakMap();
const touchedObjects = new WeakMap();

export function createAuthoredPdfAst(objects: PdfDocumentMutation['objects'], root: PdfRefValue, info?: PdfRefValue) {
  const model = createAuthoredPdfModel(objects, root, info);
  checkPdfFieldPublication(model);
  return createPdfDocumentAst(model, { documentId: 'pdf:new:' + randomUUID(), repairPageTree: false });
}

export function parsePdfDocumentAst(input: Uint8Array, options: NonNullable<Parameters<typeof createPdfDocumentAst>[1]> & { strictPageTree?: boolean; [key: string]: any } = {}) {
  const { documentId, repairPageTree, strictPageTree, fieldRules, strictFields, strictLinearization, strictContainers, strictPageFields, strictFormFields, fontChecks, imageChecks, printChecks, ...parserOptions } = options;
  const parseBudget = new PdfParseBudget(input.byteLength ?? input.length, options as ConstructorParameters<typeof PdfParseBudget>[1]);
  const model = parsePdfDocumentModel(Buffer.from(input), { ...parserOptions, parseBudget });
  parseBudget.check('page-tree','Root');
  if (strictPageTree) model.pageTree = recoverPdfPageTree(model.objects, model.catalog, true);
  const ast = createPdfDocumentAst(model, { documentId, repairPageTree, fieldRules, strictPageFields, strictFormFields, fontChecks, imageChecks, printChecks });
  if (strictContainers && ast.source.containerIssues?.length) {
    const detail=ast.source.containerIssues[0]!;
    throw Object.assign(new Error('Invalid PDF container '+JSON.stringify(detail)),{code:detail.code,detail});
  }
  if (strictLinearization && ast.source.linearization?.issues?.length) {
    const detail=ast.source.linearization.issues[0]!;
    throw Object.assign(new Error(detail.message),{code:'pdf-linearization.invalid',detail});
  }
  if (strictFields) {
    const diagnostic=ast.diagnostics.find(d=>d.code.startsWith('pdf-field.'));
    if (diagnostic) throw Object.assign(new Error('Invalid PDF field '+JSON.stringify(diagnostic.detail)), {
      code:diagnostic.code, detail:diagnostic.detail,
    });
  }
  parseBudget.check('ast','Root');
  return ast;
}

function pageTreeRepairObjects(model: PdfDocumentModel) {
  return model.getPageTree().repairs.flatMap(repair=>{
    const {ref,value,diagnostic}=repair;
    const original=model.resolve(ref) as PdfDictValue;
    const kids=original.entries.Kids;
    if (!diagnostic.omitted.length || !isPdfRef(kids)) return [repair];
    // Preserve an unshared indirect Kids array. Replacing only its owner
    // would leave an obsolete incoming edge that blocks subsequent editing.
    const owners=model.objectReferences.incoming.get(refKey(kids)) ?? [];
    if (owners.length!==1 || owners[0]!.fromKey!==refKey(ref) || owners[0]!.path.join('/')!=='Kids') return [repair];
    const changes=[{ref:kids,value:value.entries.Kids,diagnostic}];
    if (diagnostic.declaredCount!==diagnostic.recoveredCount)
      changes.push({ref,value:{kind:'dict',entries:{...original.entries,Count:diagnostic.recoveredCount}},diagnostic});
    return changes;
  });
}

export function createPdfDocumentAst(model: PdfDocumentModel, { documentId, repairPageTree = true, fieldRules, strictPageFields = false, strictFormFields = false, fontChecks, imageChecks, printChecks }: {
  documentId?: string; repairPageTree?: boolean; strictPageFields?: boolean; strictFormFields?: boolean; fontChecks?: readonly unknown[]; imageChecks?: readonly unknown[]; printChecks?: readonly PdfPrintResource[]; fieldRules?: readonly PdfFieldRule[];
} = {}) {
  const pageTreeRepairs = model.getPageTree().repairs;
  const repairObjects = pageTreeRepairs.length ? pageTreeRepairObjects(model) : pageTreeRepairs;
  const editable = repairPageTree && pageTreeRepairs.length
    ? applyPdfMutationToDocumentModel(model, { objects: repairObjects }) : model;
  if (editable !== model) editable.sourcePageTreeRepairs = pageTreeRepairs.map(repair => repair.diagnostic);
  if (strictPageFields) checkPdfPageFields(editable);
  if (strictFormFields) checkPdfFormConstraints(editable);
  if (fontChecks?.length) checkPdfFontFields(editable,fontChecks);
  if (imageChecks?.length) checkPdfImageFields(editable,imageChecks);
  if (printChecks?.length) checkPdfPrintResources(editable,printChecks);
  const sourceDigest = sha256Hex(model.originalBytes);
  const ast = freezeAst({
    kind: PDF_DOCUMENT_AST_KIND,
    ...(strictFormFields ? {strictFormFields:true} : {}),
    ...(strictPageFields ? {strictPageFields:true} : {}),
    ...(printChecks?.length ? {printChecks:freezePdfStructure(structuredClone(printChecks))} : {}),
    ...(imageChecks?.length ? {imageChecks:freezePdfStructure(structuredClone(imageChecks))} : {}),
    ...(fontChecks?.length ? {fontChecks:freezePdfStructure(structuredClone(fontChecks))} : {}),
    ...(fieldRules?.length ? {fieldRules:freezePdfStructure(structuredClone(fieldRules))} : {}),
    documentId: documentId ?? `pdf:${sourceDigest}`,
    revision: 0,
    model: editable,
    baseModel: model,
    source: Object.freeze({ format: 'pdf', digest: sourceDigest, ...extractPdfSyntax(model),
      containerIssues:freezePdfStructure(inspectPdfContainerFields(model)) }),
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
function missingPageResources(ast: Record<string, any>, replacements: ReadonlyMap<string, unknown>) {
  const {model}=ast;
  if (ast.revision || model.security.encrypted || !model.originalBytes.length || ast.pageTreeRepairs.length) return;
  const ref=model.catalog?.entries.Pages;
  if (ref?.kind!=='ref' || replacements.has(refKey(ref))) return;
  const root=model.resolve(ref);
  if (root?.kind!=='dict' || Object.hasOwn(root.entries,'Resources')) return;
  const affected=model.getPages().filter((page: Record<string, any>)=>page.inheritance.attributes.Resources.objectType==='default');
  if (!affected.length || countPdfSignatures(model)>0) return;
  // A malformed explicit dictionary or dangling reference is a separate
  // recovery decision. Never conceal it with an inherited value.
  if (affected.some((page: Record<string, any>)=>Object.hasOwn(page.dict.entries,'Resources') ||
      page.inheritance.ancestors.some((parent: any)=>Object.hasOwn(model.resolve(parent).entries,'Resources')))) return;
  return {ref,value:{kind:'dict' as const,entries:{...root.entries,Resources:{kind:'dict' as const,entries:{}}}},
    maintenance:'supply-inherited-empty-resources'};
}

// Publication must keep a catalogue with piece information bound to dated
// metadata. Repair an absent date on the first real edit of a legacy input.
// Never change an untouched file or silently override an explicit deletion.
function prepareTrailerMetadata(ast: Record<string, any>,objects: PdfDocumentMutation['objects'][number][],trailer: Record<string, any>) {
  const {model}=ast;
  const target=(ref: PdfRefValue)=>objects.find((item)=>refKey(item.ref)===refKey(ref));
  const resolve=(value: any)=>isPdfRef(value)?(target(value)??model.objects.get(refKey(value)))?.value:value;
  const fail=(field: string,reason: string)=>{
    throw Object.assign(new Error('Invalid PDF trailer /'+field+' ('+reason+')'),
      {code:'pdf-container.'+reason,field});
  };
  const root=Object.hasOwn(trailer,'Root') ? trailer.Root : model.trailer.entries.Root;
  const catalog=resolve(root);
  if (Object.hasOwn(trailer,'Root') || isPdfRef(root) && target(root)) {
    if (!isPdfRef(root)) fail('Root','indirect');
    if (catalog?.kind!=='dict' || resolve(catalog.entries.Type)?.value!=='Catalog') fail('Root','catalog');
  }
  const explicit=Object.hasOwn(trailer,'Info');
  const reference=explicit?trailer.Info:model.trailer.entries.Info;
  const value=resolve(reference);
  const version=Number(effectivePdfVersion(model));
  if (explicit || isPdfRef(reference) && target(reference)) {
    if (reference!=null && version<2 && !isPdfRef(reference)) fail('Info','indirect');
    if (reference!=null && value?.kind!=='dict') fail('Info','type');
  }
  if (catalog?.entries?.PieceInfo==null || version<1.4 || value?.entries?.ModDate!=null) return;
  const previous=model.resolve(model.trailer.entries.Info);
  if (previous?.entries?.ModDate!=null || explicit && reference==null) fail('Info','missing-modification-date');
  if (model.security.encrypted || countPdfSignatures(model)>0) return;
  if (reference!=null && value?.kind!=='dict') fail('Info','type');
  let ref=reference;
  if (!isPdfRef(ref)) {
    let largest=maxPdfObjectNumber(model);
    for (const item of objects) largest=Math.max(largest,((item)).ref.objectNumber);
    ref={kind:'ref',objectNumber:largest+1,generationNumber:0};
    trailer.Info=ref;
  }
  const ModDate='D:'+new Date().toISOString().slice(0,19).replace(/\D/g,'')+'Z';
  const change={ref,value:{kind:'dict' as const,entries:{...value?.entries,ModDate}},maintenance:'supply-piece-date'};
  const i=objects.findIndex((item)=>refKey(item.ref)===refKey(ref));
  if (i<0) objects.push(change);
  else objects[i]=change;
}

export function applyPdfDocumentAstMutation(ast: Record<string, any>, mutation: Record<string, any>, constraints?: readonly PdfFieldRule[]) {
  assertPdfDocumentAst(ast);
  const fieldRules=constraints?.length && ast.fieldRules ? [...ast.fieldRules,...constraints] : constraints?.length ? constraints : ast.fieldRules;
  const replacements = new Map<string, PdfDocumentMutation['objects'][number]>((mutation.objects ?? []).map((object: Record<string, any>) => [refKey(object.ref), object]));
  const objects = [...replacements.values()].filter((object) => !isDeepStrictEqual(ast.model.objects.get(refKey(object.ref))?.value, object.value));
  const contentStreams = (mutation.contentStreams ?? []).filter((change: Record<string, any>) => readPdfAstContentStream(ast, change.ref) !== change.ast);
  const changedTrailerEntries = Object.fromEntries(Object.entries(mutation.trailerEntries ?? {})
    .filter(([key, value]) => !isDeepStrictEqual(ast.model.trailer.entries[key], value)));
  if (objects.length === 0 && contentStreams.length === 0 && Object.keys(changedTrailerEntries).length === 0) {
    if (fieldRules?.length) validatePdfAstFields(ast as Parameters<typeof validatePdfAstFields>[0],fieldRules,true);
    return ast;
  }
  // A body edit targets the member object. The compiler owns offsets,
  // container indices and security envelopes for the entire revision.
  const encryptionRef=ast.model.trailer.entries.Encrypt;
  if (isPdfRef(encryptionRef) && replacements.has(refKey(encryptionRef)) && objects.some((item)=>refKey(item.ref)===refKey(encryptionRef))) {
    throw Object.assign(new Error('保护字典只能由文档保护操作生成。'),
      {code:'pdf-container.managed',objectRef:refKey(encryptionRef),field:'Encrypt'});
  }
  for (const {ref,value} of objects) {
    const key=refKey(ref);
    for (const stream of [ast.objectNodes.get(key)?.value,value]) if (isPdfStream(stream) &&
        ['ObjStm','XRef'].includes(ast.model.resolve(stream.dict.entries.Type)?.value))
      throw Object.assign(new Error('不能直接编辑 PDF 物理容器 '+key),{code:'pdf-container.managed',objectRef:key});
  }
  for (const key of ['Size','Prev','XRefStm','Encrypt','ID','AuthCode','AdditionalStreams','DocChecksum']) {
    if (Object.hasOwn(changedTrailerEntries,key))
      throw Object.assign(new Error('不能直接编辑 PDF 文件尾 /'+key),{code:'pdf-container.managed',field:key});
  }
  const physical=ast.source.linearization?.parameterRef;
  if (physical && objects.some((item)=>refKey(item.ref)===physical.replace(':',' '))) {
    throw Object.assign(new Error('线性化参数由编译器处理，不能在对象修订中重写。'),
      {code:'pdf-linearization.managed',objectRef:physical});
  }
  prepareTrailerMetadata(ast,objects,changedTrailerEntries);
  const resources=missingPageResources(ast,replacements);
  if (resources) objects.push(resources);
  const model = applyPdfMutationToDocumentModel(ast.model, { objects, contentStreams, trailerEntries: changedTrailerEntries },
    {shareFrozenIndex:true});
  for(const change of contentStreams) {
    checkPdfBatesChanges(model,change.ast.nodes,()=>readPdfAstContentStream(ast,change.ref)!.nodes);
  }
  const pendingObjects = new Map(ast.pendingObjects);
  const objectNodes = new Map<string, any>(ast.objectNodes);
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
  // Check the complete draft, including referenced values, before allocating
  // a revision or publishing it to undo history.
  if (fieldRules?.length) validatePdfAstFields({model,objectNodes},fieldRules,true,ast as Parameters<typeof validatePdfAstFields>[3]);
  if (ast.strictPageFields) checkPdfPageFields(model);
  if (ast.strictFormFields) checkPdfFormConstraints(model);
  if (ast.fontChecks) checkPdfFontFields(model,ast.fontChecks);
  if (ast.imageChecks) checkPdfImageFields(model,ast.imageChecks);
  if (ast.printChecks) checkPdfPrintResources(model,ast.printChecks);
  if (objects.length || Object.keys(changedTrailerEntries).length) {
    checkPdfFieldPublication(model,ast.model);
    const issues=catalogFieldDiagnostics({model,objectNodes});
    for (const detail of issues) {
      // Legacy sources can still be opened and repaired. Publishing a
      // revision must not introduce invalid dates or versioned text.
      if (detail.code!=='pdf-field.version' && detail.code!=='pdf-field.date') continue;
      if (!ast.diagnostics.some((d: Record<string, unknown>)=>d.code===detail.code && isDeepStrictEqual(d.detail,detail)))
        throw Object.assign(new Error('Invalid PDF field '+JSON.stringify(detail)),{code:detail.code,detail});
    }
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

export function readPdfAstContentStream(ast: Record<string, any>, ref: PdfRefValue, { compatibilityDepth = 0 }: Record<string, any> = {}) {
  assertPdfDocumentAst(ast);
  const stream = ast.model.objects.get(refKey(ref))?.value;
  return isPdfStream(stream) ? readPdfDocumentContentStreamAst(ast.model, stream, { ref, compatibilityDepth }) : undefined;
}

export function readPdfPageContentMember(ast: Record<string, any>,pageNumber:number,streamIndex:number,signal?:Pick<AbortSignal,'throwIfAborted'>) {
  assertPdfDocumentAst(ast);
  const page=ast.pages[pageNumber-1];
  if(!page)return;
  const raw=page.dict.entries.Contents;
  const resolved=ast.model.resolve(raw);
  const refs=Array.isArray(resolved)?resolved:[raw];
  if(streamIndex<0 || streamIndex>=refs.length)return;
  const member=(index: number,compatibilityDepth=0)=>{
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

export function readPdfAstOperation(ast: Record<string, unknown>, nodeId: string,signal?:Pick<AbortSignal,'throwIfAborted'>) {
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

export function assertPdfDocumentAst(ast: Record<string, unknown>) {
  if (!ast || ast.kind !== PDF_DOCUMENT_AST_KIND || !lineages.has(ast)) {
    throw new TypeError('PDF document AST is invalid');
  }
}

function refKey(ref: PdfRefValue) {
  return objectKey(ref.objectNumber, ref.generationNumber);
}

const frozenMaps = new WeakSet();
const frozenMapCopies = new WeakMap();
function readonlyMap<K, V>(map: Map<K,V>): ReadonlyMap<K,V> {
  if (frozenMaps.has(map)) return map;
  if (frozenMapCopies.has(map)) return frozenMapCopies.get(map);
  // Map iterators and get need the actual receiver, while mutations must never reach the snapshot.
  const snapshot = new Proxy(map, {
    get(target, key: string | symbol) {
      if (key === 'set' || key === 'delete' || key === 'clear') return () => { throw new TypeError('PDF AST snapshot is read-only'); };
      if (key === 'forEach') return (callback: (...args: any[]) => any, owner: Record<string, unknown>) => target.forEach((value, name) => callback.call(owner, value, name, snapshot));
      if (key === 'size') return target.size;
      if (key === 'entries' || key === 'values' || key === 'keys' || key === 'has'
          || key === 'get' || key === Symbol.iterator) return (target as Record<PropertyKey, any>)[key].bind(target);
      return Reflect.get(target, key, snapshot);
    },
  });
  frozenMaps.add(snapshot);
  frozenMapCopies.set(map,snapshot);
  return snapshot;
}

function createObjectNodes(model: PdfDocumentModel) {
  return new Map([...model.objects.entries()].map(([key, object]) => [
    key,
    pdfObjectNode(model, key, object, object.value, 'clean'),
  ]));
}

const immutableValues = new WeakSet();
function freezePdfStructure<T>(value: T): T;
function freezePdfStructure<T>(value: T): T {
  if (!value || typeof value !== 'object' || ArrayBuffer.isView(value) || immutableValues.has(value)) return value;
  immutableValues.add(value);
  if (value instanceof Map) {
    if (frozenMaps.has(value)) return value;
    for (const entry of value.values()) freezePdfStructure(entry);
    return readonlyMap(value) as T;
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
      if ((value as {kind?: string}).kind==='stream' && key==='data') markPdfStreamDataFrozen(value as T & PdfStreamValue);
    } else if (property instanceof Map && descriptor.writable) {
      freezePdfStructure(property);
      (value as Record<string, unknown>)[key]=readonlyMap(property);
    } else if (property && typeof property==='object') freezePdfStructure(property);
  }
  return Object.freeze(value);
}

function pdfObjectNode(model: PdfDocumentModel, key: string, {objectNumber, generationNumber}: Record<string, any>, value: unknown, dirtyState: string) {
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

function unresolvedDiagnostics(model: PdfDocumentModel) {
  return model.objectReferences.unresolved.map(edge => Object.freeze({
    code: 'pdf-reference.unresolved',
    severity: 'warning',
    ref: edge.to,
    ...(edge.from ? {ownerRef:edge.from} : {}),
    path: Object.freeze([...edge.path]),
    source: edge.fromKey ? model.objectSources.get(edge.fromKey) : model.xref.revisions[0]?.startOffset,
  }));
}

function syntaxDiagnostics(source: Record<string, any>) {
  return [
    ...(source.containerIssues ?? []).map((detail: Record<string, any>)=>Object.freeze({severity:'warning',code:detail.code,detail})),
    ...(source.dictionaryConflicts ?? []).map((detail: any)=>Object.freeze({severity:'error',code:'pdf-dictionary.duplicate-key',detail})),
    ...(source.crossReferenceRepairs ?? []).map((detail: any)=>Object.freeze({severity:'warning',code:'pdf-xref.recovered',detail})),
    ...(source.pageTreeRepairs ?? []).map((detail: any)=>Object.freeze({severity:'warning',code:'pdf-pages.recovered',detail})),
    ...(source.ending?.incompleteAt!==undefined ? [Object.freeze({severity:'error',code:'pdf-xref.incomplete-revision',
      offset:source.ending.incompleteAt,message:'最后一个完整修订后仍有未确认的数据，只允许检查已解析的修订。'})] : []),
  ];
}

function fieldDiagnostics(ast: Record<string, any>) {
  const issues=catalogFieldDiagnostics(ast as Parameters<typeof catalogFieldDiagnostics>[0]);
  for (const observation of restrictedPdfFields(ast.model).values()) issues.push(observation.detail);
  if (ast.fieldRules) issues.push(...validatePdfAstFields(ast as Parameters<typeof validatePdfAstFields>[0],ast.fieldRules));
  const seen=new Set();
  return issues.flatMap(detail=>{
    const id=JSON.stringify(detail);
    if (seen.has(id)) return [];
    seen.add(id);
    return [Object.freeze({code:detail.code,severity:'warning',detail:freezePdfStructure(detail)})];
  });
}

function freezeAst<T extends Record<string, any>>(value: T, sharedPages: readonly ParsedPdfPage[] | undefined = undefined) {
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
    diagnostics: Object.freeze([...syntaxDiagnostics(value.source),...unresolvedDiagnostics(value.model),...fieldDiagnostics(value)]),
    pages: sharedPages ?? Object.freeze(value.model.getPages().map((page: PdfPageModel) => {
      const objectMeta = value.objectNodes.get(refKey(page.pageRef!))?.meta;
      return Object.freeze({
        ...page,
        meta: createNodeMeta({
          ...objectMeta,
          nodeId: `pdf:page:${page.pageRef!.objectNumber}:${page.pageRef!.generationNumber}`,
          dirtyState: objectMeta?.dirtyState ?? 'clean',
        }),
      });
    })),
  });
}

const historyCheckpoints = new WeakMap();

// A live reader keeps the exact AST. Once collected, reconstruct only the
// derived maps from immutable changed nodes and the same base document.
export function pdfAstHistoryCheckpoint(initial: Record<string, any>, current: Record<string, any>) {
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
