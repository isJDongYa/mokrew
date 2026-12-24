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
import { optionalField, itemAt, isList } from '@mokrew/contracts/field-values';
import type { PdfContentAstNode, PdfContentStreamAst } from '../pdfTypes.js';
import { isDeepStrictEqual } from 'node:util';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { createPdfContentOperator, parsePdfContentStreamAst, serializePdfContentAstNode, validatePdfContentStreamAst } from '../content/pdfContentStream.js';
import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';
import { isPdfName, type PdfStreamValue, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';

import type { PdfValue, PdfDictValue } from '@mokrew/document/pdf/syntax/pdfValues';
type PdfRef = Readonly<{ kind: 'ref'; objectNumber: number; generationNumber: number }>;
type PdfRefNumbers = Pick<PdfRef, 'objectNumber' | 'generationNumber'>;
type PdfStream = PdfStreamValue;
type Span = Readonly<{ start: number; end: number }>;
type OperandSource = Readonly<{ streamIndex:number; ref?:PdfRef; sourceSpan:Span; count:number }>;
type NodeMeta = ReturnType<typeof createNodeMeta>;
type Diagnostic = Readonly<{ code: string; severity: 'error' | 'warning'; operator?: string; sourceSpan?: Span; message: string }>;
type Operation = Readonly<PdfContentAstNode>;
type IdentifiedOperation = Operation & Readonly<{ nodeId: string; meta: NodeMeta }>;
type OperationInput = Pick<Operation, 'operator' | 'operands'>
  & Partial<Omit<Operation, 'operator' | 'operands'>>
  & { nodeId?: string; meta?: Pick<NodeMeta, 'nodeId'> };

export type ContentAst = Readonly<{
  kind: 'content-stream';
  ref?: PdfRef;
  meta: NodeMeta;
  nodes: readonly IdentifiedOperation[];
  sourceLength: number;
  trailingOperandCount: number;
  trailingOperands?: readonly PdfValue[];
  trailingSpan?: Span;
  compatibilityDepth: number;
  diagnostics: readonly Diagnostic[];
  opaque: boolean;
  continued?:boolean;
}>;

type RefModel = {
  objects: ReadonlyMap<string, { objectNumber: number; generationNumber: number; value: PdfValue }>;
};
type Replacement = Readonly<{ ref: PdfRefNumbers; ast: ContentAst }>;
type ObjectMutation = {
  objects?: readonly { ref: PdfRefNumbers; value: PdfValue }[];
  contentStreams?: readonly Replacement[];
};

type ContentLineage = {
  nextGeneration: number;
  nextOperation: number;
  nextDirectStream: number;
  directIds: WeakMap<object, string>;
  parsed: Map<object, {key:string; ast:ContentAst; bytes:number}>;
  bytes:number;
  evicted:number;
};
type ModelContents = {
  lineage: ContentLineage;
  generations: ReadonlyMap<string, number>;
  edited: ReadonlyMap<string, ContentAst>;
  refs?: WeakMap<object, PdfRef>;
};
type ContentSource = {
  lineage: ContentLineage;
  decoded?: Buffer;
  authored?: boolean;
  incomplete?: boolean;
  original?: ContentAst;
  origins: Map<string, { operation: IdentifiedOperation; leadingStart: number }>;
};

const modelContents = new WeakMap<RefModel, ModelContents>();
const contentSources = new WeakMap<ContentAst, ContentSource>();

const maxContentEntries=128;
const maxContentBytes=32*1024*1024;

export function pdfContentCacheUsage(model:RefModel) {
  const {lineage,edited}=getModelContents(model);
  return {entries:lineage.parsed.size,estimatedBytes:lineage.bytes,evicted:lineage.evicted,
    editedStreams:edited.size,maxEntries:maxContentEntries,maxBytes:maxContentBytes};
}

// Only the original decoded programs are replaceable. The edited programs and
// their byte origins are part of the immutable history, even after eviction.
export function evictPdfContentCache(model:RefModel) {
  const contents=getModelContents(model);
  const {lineage}=contents;
  lineage.parsed.clear();
  lineage.bytes=0;
  delete contents.refs;
}

function getModelContents(model: RefModel): ModelContents {
  let contents = modelContents.get(model);
  if (!contents) {
    contents = {
      lineage: { nextGeneration:0, nextOperation:0, nextDirectStream:0, directIds:new WeakMap<object, string>(),
        parsed:new Map<object, { key: string; ast: ContentAst; bytes: number; }>(), bytes:0, evicted:0 },
      generations: new Map<string, number>(),
      edited: new Map<string, ContentAst>(),
    };
    modelContents.set(model, contents);
  }
  return contents;
}

function refKey(ref: PdfRefNumbers) {
  return objectKey(ref.objectNumber, ref.generationNumber);
}

function indirectRef(ref: PdfRefNumbers): PdfRef {
  return Object.freeze({ kind: 'ref', objectNumber: ref.objectNumber, generationNumber: ref.generationNumber });
}

function getStreamRef(model: RefModel, contents: ModelContents, stream: PdfStream) {
  if (!contents.refs) {
    const refs = new WeakMap<object, PdfRef>();
    for (const object of model.objects.values()) {
      const value = object.value;
      if (value && typeof value === 'object' && 'kind' in value && value.kind === 'stream') {
        refs.set(value, indirectRef(object));
      }
    }
    contents.refs = refs;
  }
  return contents.refs.get(stream);
}

function sameStreamStorage(previous: unknown, next: unknown) {
  if (!isPdfStream(previous) || !isPdfStream(next)) return false;
  const prior = previous;
  const updated = next;
  if (!prior.data.equals(updated.data)) return false;
  return ['F', 'Filter', 'DecodeParms', 'DP', 'FFilter', 'FDecodeParms']
    .every(key => isDeepStrictEqual(prior.dict.entries[key], updated.dict.entries[key]));
}

export function inheritPdfDocumentContentStreams(model: RefModel, next: RefModel, mutation: ObjectMutation) {
  const { lineage, generations, edited } = getModelContents(model);
  const objects = mutation.objects ?? [];
  const contentStreams = mutation.contentStreams ?? [];
  if (objects.length === 0 && contentStreams.length === 0) {
    modelContents.set(next, { lineage, generations, edited });
    return;
  }
  const nextGenerations = new Map(generations);
  const nextEdited = new Map(edited);
  for (const {ref, value} of objects) {
    const key = refKey(ref);
    const previous = model.objects.get(key)?.value;
    if (previous === value || sameStreamStorage(previous, value)) continue;
    nextGenerations.set(key, ++lineage.nextGeneration);
    nextEdited.delete(key);
  }
  for (const {ref, ast} of contentStreams) {
    const key = refKey(ref);
    const value = next.objects.get(key)?.value;
    const source = contentSources.get(ast);
    if (!ast.ref || refKey(ast.ref) !== key || !value || typeof value !== 'object'
        || !('kind' in value) || value.kind !== 'stream' || !source || ast.opaque) {
      throw new TypeError('PDF content AST edit does not belong to a resolved content stream');
    }
    if (source.lineage !== lineage) throw new Error('PDF content AST edit belongs to another document');
    const previous = model.objects.get(key)?.value;
    if (isPdfStream(previous)) {
      const current = readPdfDocumentContentStreamAst(model, previous, { ref });
      if (source !== contentSources.get(current)) throw new Error('PDF content AST edit belongs to a replaced content stream');
    } else if (!source.authored || model.objects.has(key)) {
      throw new Error('PDF content AST edit belongs to a replaced content stream');
    }
    if (ast === source.original && !source.authored) nextEdited.delete(key);
    else nextEdited.set(key, ast);
  }
  modelContents.set(next, { lineage, generations: nextGenerations, edited: nextEdited });
}

// Generations and edits use copy-on-write. Restoring a checkpoint must not
// reassign node IDs, re-run command code, or retain an old object index.
export function capturePdfContentHistory(model: RefModel) {
  const {lineage, generations, edited}=getModelContents(model);
  return (fresh:RefModel)=>{
    if (modelContents.has(fresh) || Object.isFrozen(fresh)) throw new Error('PDF 历史只能恢复到新的文档模型');
    modelContents.set(fresh,{lineage,generations,edited});
  };
}

export function readEditedPdfContentStreams(model: RefModel) {
  return new Map(getModelContents(model).edited);
}

function immutableDict(value: PdfDictValue): PdfDictValue {
  const entries = Object.fromEntries(Object.entries(value.entries).map(([key, entry]) => [key, immutableOperand(entry)]));
  return Object.freeze({...value,entries:Object.freeze(entries)});
}

function immutableOperand(value: PdfValue): PdfValue {
  if (!value || typeof value !== 'object') return value;
  if (isList(value)) {
    const values = value.map(immutableOperand);
    Object.freeze(values);
    return values;
  }
  if (value.kind === 'dict') return immutableDict(value);
  if (value.kind === 'stream') return Object.freeze({...value,dict:immutableDict(value.dict),data:Buffer.from(value.data)});
  return Object.freeze({...value});
}

function immutableInlineImage(image: Operation['inlineImage']): Operation['inlineImage'] {
  if (!image) return undefined;
  const data = Buffer.from(image.data);
  return Object.freeze({ dict: immutableDict(image.dict),
    spans: Object.freeze(Object.fromEntries(Object.entries(image.spans).map(([key, span]) => [key, Object.freeze({...span})]))),
    get data() { return Buffer.from(data); },
  });
}

function freezeOperation(node: OperationInput, nodeId: string, parentId: string,
    dirtyState: 'clean' | 'modified' | 'created', span: Span | null | undefined = node.sourceSpan): IdentifiedOperation {
  const sourceSpan = Object.freeze(span ? { ...span } : { start: 0, end: 0 });
  const meta = createNodeMeta({
    nodeId,
    ...(span ? { sourceAnchor: { containerId: parentId, locator: 'decoded-operation', sourceSpan } } : {}),
    dirtyState,
  });
  return Object.freeze({
    ...createPdfContentOperator(node.operator, Object.freeze(node.operands.map(immutableOperand)),
      node.ignoredInCompatibility ? 1 : 0),
    ...(node.inlineImage === undefined ? {} : { ...optionalField('inlineImage', immutableInlineImage(node.inlineImage)) }),
    ...(node.operandError === 'inline-image-filter' ? { operandError: node.operandError } : {}),
    nodeId, meta, sourceSpan,
  });
}

function compatibilityView(ast: ContentAst, initialDepth: number): ContentAst;
function compatibilityView(ast: PdfContentStreamAst, initialDepth: number): PdfContentStreamAst;
function compatibilityView(ast: PdfContentStreamAst, initialDepth: number): PdfContentStreamAst {
  let compatibilityDepth = initialDepth;
  let changed = false;
  const nodes = ast.nodes.map(operation => {
    const ignored = !operation.supported && compatibilityDepth > 0;
    if (!operation.operandError && operation.operator === 'BX') compatibilityDepth += 1;
    if (!operation.operandError && operation.operator === 'EX') compatibilityDepth = Math.max(0, compatibilityDepth - 1);
    if (ignored === Boolean(operation.ignoredInCompatibility)) return operation;
    changed = true;
    return Object.freeze({ ...operation, ignoredInCompatibility: ignored });
  });
  if (!changed && ast.compatibilityDepth === compatibilityDepth) return ast;
  return Object.freeze({
    ...ast, compatibilityDepth, nodes: Object.freeze(nodes),
    diagnostics: contentDiagnostics(nodes),
  });
}

function contentDiagnostics(nodes: readonly PdfContentAstNode[]) {
  return Object.freeze(validatePdfContentStreamAst({ nodes }).map((problem: Diagnostic) => Object.freeze(problem)));
}

function isIdentified(ast: PdfContentStreamAst): ast is ContentAst {
  return "meta" in ast;
}

// Page content arrays are a single program. Keep each physical stream AST
// independent so a stream reused elsewhere never inherits another call's
// operands, and the writer never copies a prefix into a second stream.
export function createPdfPageContentSequence(pageNumber?:number,readAhead?:(index:number)=>ContentAst|undefined) {
  let prefix:PdfValue[]=[];
  let sources:OperandSource[]=[];
  let continuations=new Map<number,ContentAst>();
  return next;
  function next(ast:ContentAst, streamIndex:number, depth:number, ref:PdfRef|undefined):ContentAst;
  function next(ast:PdfContentStreamAst, streamIndex:number, depth:number, ref:PdfRef|undefined):PdfContentStreamAst;
  function next(ast:PdfContentStreamAst, streamIndex:number, depth:number, ref:PdfRef|undefined):PdfContentStreamAst {
    if (isIdentified(ast) && pageNumber && readAhead && ast.opaque && !continuations.has(streamIndex) && contentSources.get(ast)?.incomplete) {
      continuations=continuedPageStreams(pageNumber,streamIndex,ast,depth,readAhead);
    }
    const continued=continuations.get(streamIndex);
    if (continued) {
      ast=continued;
      continuations.delete(streamIndex);
    }
    if (ast.opaque) {
      prefix=[];sources=[];
      return ast;
    }
    const first=ast.nodes[0];
    let view=ast;
    if (prefix.length && first) {
      const argumentsForCall=Object.freeze(prefix.concat(first.operands));
      const part=Object.freeze({streamIndex,...(ref !== undefined && { ref }),sourceSpan:first.sourceSpan,count:first.operands.length});
      const {operandError, ...entry}=first;
      const call=Object.freeze({...entry,...createPdfContentOperator(first.operator,argumentsForCall,depth),
        ...(operandError==='inline-image-filter'?{operandError}:{}),operandSources:Object.freeze([...sources,part])});
      const nodes=Object.freeze([call,...ast.nodes.slice(1)]);
      view=compatibilityView(Object.freeze({...ast,nodes,diagnostics:contentDiagnostics(nodes)}),depth);
      prefix=[];sources=[];
    }
    if (ast.trailingOperands?.length && ast.trailingSpan) {
      if (prefix.length+ast.trailingOperands.length>1_000_000) {
        throw Object.assign(new RangeError('PDF page operand limit'),{code:'PDF_CONTENT_LIMIT',stage:'content',metric:'operands',limit:1_000_000});
      }
      for(const value of ast.trailingOperands) prefix.push(value);
      sources.push(Object.freeze({streamIndex,...(ref !== undefined && { ref }),sourceSpan:ast.trailingSpan,count:ast.trailingOperands.length}));
    }
    return view;
  };
}

// A dictionary, array or string can start in one /Contents member and close
// in the next. Only retry an actual EOF in an original decoded program.
// Keep the occurrence-specific nodes detached from all mutable stream views.
function continuedPageStreams(page:number,first:number,head:ContentAst,depth:number,readAhead:(index:number)=>ContentAst|undefined) {
  const views=new Map<number,ContentAst>();
  const parts:{ast:ContentAst;ref:PdfRef;start:number;end:number;streamIndex:number;data:Buffer}[]=[];
  let length=0;
  for(let index=first;index<first+16;index++) {
    const ast=index===first?head:readAhead(index);
    if(!ast?.ref)break;
    const source=contentSources.get(ast);
    if(!source?.decoded || source.authored || source.original!==ast || source.decoded.length>maxContentBytes-length)break;
    parts.push({ast,ref:ast.ref,start:length,end:length+source.decoded.length,streamIndex:index,data:source.decoded});
    length+=source.decoded.length;
    if(index===first || !source.decoded.length)continue;
    let joined: PdfContentStreamAst;
    try {
      joined=parsePdfContentStreamAst(Buffer.concat(parts.map(part=>part.data),length),depth);
    } catch(error) {
      if(error instanceof Error && 'code' in error && error.code==='unexpected-end')continue;
      break;
    }
    const last=itemAt(parts,parts.length-1);
    if(joined.trailingSpan && joined.trailingSpan.start<last.start)continue;
    if(!joined.nodes.some(op=>op.sourceSpan.start<head.sourceLength && op.sourceSpan.end>head.sourceLength))break;
    let cursor=0;
    for(const part of parts) {
      const nodes:IdentifiedOperation[]=[];
      while(cursor<joined.nodes.length && itemAt(joined.nodes, cursor).sourceSpan.end<=part.end) {
        const operation=itemAt(joined.nodes, cursor++);
        const {start,end}=operation.sourceSpan;
        let input:OperationInput=operation;
        if ('inlineImage' in operation && operation.inlineImage) {
          const {inlineImage}=operation;
          if(start<part.start || !inlineImage.spans.ei)return new Map<number,ContentAst>();
          const spans=Object.fromEntries(Object.entries(inlineImage.spans).map(([name,value])=>{
            const span=value;
            return [name,{start:span.start-part.start,end:span.end-part.start}];
          }));
          input={...operation,inlineImage:{...inlineImage,spans}};
        }
        const fragments=Object.freeze(parts.filter(piece=>piece.end>start && piece.start<end && piece.start<piece.end)
          .map(piece=>Object.freeze({streamIndex:piece.streamIndex,ref:piece.ref,sourceSpan:Object.freeze({
            start:Math.max(0,start-piece.start),end:Math.min(end,piece.end)-piece.start,
          })})));
        const parent=part.ast.meta.nodeId;
        const nodeId=parent+':page:'+page+':'+part.streamIndex+':op:'+nodes.length;
        const node=freezeOperation(input,nodeId,parent,'clean',itemAt(fragments,fragments.length-1).sourceSpan);
        nodes.push(Object.freeze({...node,fragments}));
      }
      const view=compatibilityView(Object.freeze({
        kind:'content-stream' as const,ref:part.ref,meta:part.ast.meta,nodes:Object.freeze(nodes),sourceLength:part.data.length,
        opaque:false,continued:true,compatibilityDepth:0,diagnostics:contentDiagnostics(nodes),
        trailingOperandCount:part===last?joined.trailingOperandCount:0,
        ...(part===last && joined.trailingSpan ? {
          trailingOperands:Object.freeze((joined.trailingOperands ?? []).map(immutableOperand)),
          trailingSpan:Object.freeze({start:joined.trailingSpan.start-last.start,end:joined.trailingSpan.end-last.start}),
        }:{}),
      }),depth);
      views.set(part.streamIndex,view);
      depth=view.compatibilityDepth;
    }
    break;
  }
  return views;
}

function decodeContentAst(model: RefModel, stream: PdfStream, ref: PdfRef | undefined, nodeId: string, lineage: ContentLineage) {
  const source: ContentSource = { lineage, origins: new Map<string, { operation: IdentifiedOperation; leadingStart: number; }>() };
  const meta = createNodeMeta({
    nodeId,
    sourceAnchor: { containerId: 'pdf-file', locator: ref ? `${refKey(ref)} obj stream` : 'direct-content-stream' },
    dirtyState: 'clean',
  });
  let ast: ContentAst;
  try {
    // Some writers emit a zero-byte Flate content stream for a blank page.
    // Only accept this exact representation, without changing general Flate
    // handling for truncated payloads, images, embedded files or predictors.
    const {Length,Filter,DecodeParms,DP}=stream.dict.entries;
    const filter=Filter;
    const empty=Length===0 && stream.data.length===0 && isPdfName(filter) &&
      filter.value==='FlateDecode' && DecodeParms===undefined && DP===undefined;
    source.decoded = empty ? Buffer.alloc(0) : decodePdfEmbeddedStreamData(model.objects, stream);
    const parsed = parsePdfContentStreamAst(source.decoded);
    let leadingStart = 0;
    const nodes = parsed.nodes.map((operation: OperationInput, index: number) => {
      const node = freezeOperation(operation, `${nodeId}:op:${index}`, nodeId, 'clean');
      source.origins.set(node.nodeId, { operation: node, leadingStart });
      leadingStart = node.sourceSpan.end;
      return node;
    });
    const diagnostics = contentDiagnostics(nodes);
    // Keep the parsed prefix inspectable. Without an EI boundary we cannot
    // establish which remaining bytes are instructions and which are pixels.
    const opaque = diagnostics.some((item:Diagnostic)=>item.code==='pdf-content.incomplete-inline-image');
    ast = Object.freeze({
      ...parsed, kind: 'content-stream', ...(ref !== undefined && { ref }), meta, nodes: Object.freeze(nodes), opaque, diagnostics,
      ...(parsed.trailingOperands && parsed.trailingSpan ? {trailingOperands:Object.freeze(parsed.trailingOperands.map(immutableOperand)),
        trailingSpan:Object.freeze(parsed.trailingSpan)} : {}),
    });
  } catch (error) {
    source.incomplete=!!source.decoded && error instanceof Error && 'code' in error && error.code==='unexpected-end';
    const offset = error instanceof Error && 'offset' in error && typeof error.offset === 'number' ? error.offset : undefined;
    const diagnostic: Diagnostic = Object.freeze({
      code: source.decoded ? 'pdf-content.syntax' : 'pdf-content.decode',
      severity: 'error',
      message: error instanceof Error ? error.message : String(error),
      ...(offset === undefined ? {} : { sourceSpan: Object.freeze({ start: offset, end: offset }) }),
    });
    ast = Object.freeze({
      kind: 'content-stream', ...(ref !== undefined && { ref }), meta, nodes: Object.freeze([]),
      sourceLength: source.decoded?.length ?? stream.data.length,
      trailingOperandCount: 0, compatibilityDepth: 0, opaque: true,
      diagnostics: Object.freeze([diagnostic]),
    });
  }
  source.original = ast;
  contentSources.set(ast, source);
  return ast;
}

export function readPdfDocumentContentStreamAst(model: RefModel, stream: PdfStream,
    { ref, compatibilityDepth = 0 }: { ref?: PdfRefNumbers; compatibilityDepth?: number } = {}) {
  if (!stream || stream.kind !== 'stream') throw new TypeError('PDF content AST requires a stream object');
  const contents = getModelContents(model);
  const resolved = ref && model.objects.get(refKey(ref))?.value === stream
    ? indirectRef(ref) : getStreamRef(model, contents, stream);
  const key = resolved ? refKey(resolved) : undefined;
  const edited = key === undefined ? undefined : contents.edited.get(key);
  if (edited) return contentCompatibilityView(edited, compatibilityDepth);
  const generations = contents.generations;
  const lineage = contents.lineage;
  const cached=lineage.parsed.get(stream);
  const generation = key === undefined ? 0 : generations.get(key) ?? 0;
  const sourceKey = resolved ? `${key}:${generation}` : 'direct';
  if (cached) {
    lineage.parsed.delete(stream);
    if (cached.key===sourceKey) {
      lineage.parsed.set(stream,cached);
      return contentCompatibilityView(cached.ast,compatibilityDepth);
    }
    lineage.bytes-=cached.bytes;
  }
  const nodeId=resolved ? `pdf:content:${resolved.objectNumber}:${resolved.generationNumber}:${generation}`
    : lineage.directIds.get(stream) ?? `pdf:content:direct:${++lineage.nextDirectStream}`;
  if (!resolved) lineage.directIds.set(stream,nodeId);
  const ast=decodeContentAst(model,stream,resolved,nodeId,lineage);
  const bytes=ast.sourceLength+ast.nodes.length*192;
  if (bytes<=maxContentBytes) {
    lineage.parsed.set(stream,{key:sourceKey,ast,bytes});
    lineage.bytes+=bytes;
    while (lineage.parsed.size>maxContentEntries || lineage.bytes>maxContentBytes) {
      const entry=lineage.parsed.entries().next();
      if (entry.done) break;
      const [oldest, previous]=entry.value;
      lineage.bytes-=previous.bytes;
      lineage.parsed.delete(oldest);
      lineage.evicted++;
    }
  }
  return contentCompatibilityView(ast, compatibilityDepth);
}

function contentCompatibilityView(ast: ContentAst, depth: number) {
  if (depth === 0 || ast.opaque) return ast;
  const view = compatibilityView(ast, depth);
  const source = contentSources.get(ast);
  if (view !== ast && source) contentSources.set(view, source);
  return view;
}

function renderedOperationEqual(left: Operation, right: OperationInput) {
  return left.operator === right.operator && isDeepStrictEqual(left.operands, right.operands)
    && isDeepStrictEqual(left.inlineImage, right.inlineImage);
}

export function replacePdfContentStreamAstNodes(ast: ContentAst, operations: readonly OperationInput[]): ContentAst {
  const source = contentSources.get(ast);
  if (!source?.original || ast.opaque) throw new Error('An opaque PDF stream has no editable operations');
  const existing = new Map(ast.nodes.map(node => [node.nodeId, node]));
  const seen = new Set<string>();
  const nodes = operations.map((operation) => {
    const requestedId = operation.nodeId ?? operation.meta?.nodeId;
    if (requestedId === undefined) {
      const nodeId = `${ast.meta.nodeId}:new:${++source.lineage.nextOperation}`;
      return freezeOperation(operation, nodeId, ast.meta.nodeId, 'created', null);
    }
    const prior = existing.get(requestedId);
    if (!prior || seen.has(requestedId)) throw new Error(`Invalid or repeated PDF operation identity ${requestedId}`);
    seen.add(requestedId);
    if (operation === prior || renderedOperationEqual(prior, operation)) return prior;
    const origin = source.origins.get(requestedId)?.operation;
    if (origin && renderedOperationEqual(origin, operation)) return origin;
    return freezeOperation(operation, prior.nodeId, ast.meta.nodeId, origin ? 'modified' : 'created', origin?.sourceSpan ?? null);
  });
  if (nodes.length === ast.nodes.length && nodes.every((operation, index) => operation === ast.nodes[index])) return ast;
  const original = source.original;
  if (nodes.length === original.nodes.length && nodes.every((operation, index) => operation === original.nodes[index])) return original;
  const draft: ContentAst = Object.freeze({
    ...ast, meta: createNodeMeta({ ...ast.meta, dirtyState: 'modified' }),
    nodes: Object.freeze(nodes), diagnostics: contentDiagnostics(nodes),
  });
  const next = compatibilityView(draft, 0);
  contentSources.set(next, source);
  return next;
}

/** Attach new or copied operators to a new indirect stream without creating PDF bytes. */
export function createPdfAuthoredContentStreamAst(model: RefModel, newRef: PdfRefNumbers,
    operations: readonly OperationInput[], copiedFrom?: ContentAst): ContentAst {
  const { lineage } = getModelContents(model);
  const ref = indirectRef(newRef);
  if (model.objects.has(refKey(ref))) throw new Error('An authored PDF stream requires a new object reference');
  const prior = copiedFrom ? contentSources.get(copiedFrom) : undefined;
  if (copiedFrom && (!prior?.decoded || copiedFrom.opaque || prior.lineage !== lineage)) {
    throw new Error('An authored PDF stream requires a readable source from the same document');
  }
  const id = `pdf:content:${ref.objectNumber}:${ref.generationNumber}:${++lineage.nextGeneration}`;
  const decoded = prior?.decoded ?? Buffer.alloc(0);
  const source: ContentSource = { lineage, authored: true, decoded, origins: new Map<string, { operation: IdentifiedOperation; leadingStart: number; }>() };
  const copiedIds = new Map<string, string>();
  const currentIds = new Set(copiedFrom?.nodes.map(node => node.nodeId));
  const nodes = (prior?.original?.nodes ?? []).map((node, index) => {
    const copy = freezeOperation(node, `${id}:op:${index}`, id, 'clean');
    copiedIds.set(node.nodeId, copy.nodeId);
    const origin = prior?.origins.get(node.nodeId);
    if (!origin) throw new Error('A copied PDF operation has no source span');
    source.origins.set(copy.nodeId, { operation: copy, leadingStart: origin.leadingStart });
    return copy;
  });
  const original: ContentAst = Object.freeze({
    kind: 'content-stream', ref,
    meta: createNodeMeta({ nodeId: id, dirtyState: 'created' }),
    sourceLength: decoded.length,
    trailingOperandCount: prior?.original?.trailingOperandCount ?? 0,
    ...(prior?.original?.trailingOperands ? {trailingOperands:prior.original.trailingOperands,trailingSpan:prior.original.trailingSpan} : {}),
    compatibilityDepth: prior?.original?.compatibilityDepth ?? 0,
    diagnostics: contentDiagnostics(nodes),
    nodes: Object.freeze(nodes), opaque: false,
  });
  source.original = original;
  contentSources.set(original, source);
  return replacePdfContentStreamAstNodes(original, operations.map(operation => {
    const { nodeId, meta, ...payload } = operation;
    const priorId = nodeId ?? meta?.nodeId;
    if (priorId === undefined) return payload;
    if (!currentIds.has(priorId)) throw new Error(`Invalid copied PDF operation identity ${priorId}`);
    return { ...payload, ...optionalField('nodeId', copiedIds.get(priorId)) };
  }));
}

/** PDF output materialization is intentionally separate from a node edit or a renderer read. */
export function encodeEditedPdfContentStream(ast: ContentAst) {
  const source = contentSources.get(ast);
  if (!source?.decoded || !source.original || ast.opaque) throw new Error('An opaque PDF stream cannot be encoded as content operations');
  const original = source.original;
  if (ast === original) return Buffer.from(source.decoded);
  const parts: Buffer[] = [];
  const newline = Buffer.from('\n');
  let priorOriginal: IdentifiedOperation | undefined;
  for (const operation of ast.nodes) {
    const origin = source.origins.get(operation.nodeId);
    if (operation.operandError==='operand-range' && origin?.operation!==operation) {
      throw Object.assign(new Error('Out-of-range operand for '+operation.operator),{
        code:'pdf-content.operand-range',nodeId:operation.nodeId,
      });
    }
    if (!origin) {
      parts.push(newline, serializePdfContentAstNode(operation), newline);
      priorOriginal = undefined;
      continue;
    }
    const span = origin.operation.sourceSpan;
    if (parts.length && priorOriginal?.sourceSpan.end !== origin.leadingStart) parts.push(newline);
    parts.push(source.decoded.subarray(origin.leadingStart, span.start));
    parts.push(operation === origin.operation ? source.decoded.subarray(span.start, span.end) : serializePdfContentAstNode(operation));
    priorOriginal = origin.operation;
  }
  parts.push(source.decoded.subarray(original.nodes.at(-1)?.sourceSpan.end ?? 0));
  return Buffer.concat(parts);
}
