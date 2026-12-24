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
import { shape, finite, optional, text, strings, reader } from '@mokrew/contracts/response-checks';
import { optionalField, object, itemAt, isList } from '@mokrew/contracts/field-values';
import type { PdfEnvironment } from '../pdfTypes.js';
import { publicPdfDiagnostics, publicContentDiagnostics } from './pdfAgentDiagnostics.js';
import { pdfPageViewportSize,pdfPageUserSpaceTransform,pdfPageToUserTransform } from '../geometry/pdfPageGeometry.js';
import { restrictedPdfObjects } from './pdfRestrictedObjects.js';
import { readOcrCandidates } from './pdfOcrCandidates.js';
import { pdfQueryBudget } from './pdfQueryBudget.js';
import { assertPdfDocumentAst } from './pdfDocumentAst.js';
import { PdfCertificateRequired, PdfPasswordRequired, summarizePdfAccess } from './pdfDocumentAccess.js';
import type { PdfReadAccess } from '@mokrew/contracts/document-engine';
import { planPdfCompilation } from './pdfDocumentCompiler.js';
import { extractPdfPageLabels } from './pdfPageLabelStructure.js';
import { readPdfPageDecorations } from '../editing/pdfPageDecorations.js';
import { measurePdfPagePath, readPdfPageMeasurements } from './pdfAnnotationMeasurement.js';
import { readPdfSemanticAst,selectPdfPages } from './pdfSemanticAst.js';
import { pdfTableBoundaryReview } from './pdfTableBoundaryReview.js';
import type { PdfObjectHitContext } from '../geometry/pdfObjectPoint.js';
import type { AttachmentBinding } from './pdfAttachmentResources.js';
import { record } from '@mokrew/contracts/schema';
import { type PdfValue, type PdfStreamValue, isPdfDict, isPdfRef, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfVersionDeclarations } from '@mokrew/document/pdf/document/pdfVersion';
import { readPdfAstContentStream, readPdfAstOperation, readPdfPageContentMember } from './pdfDocumentAst.js';
import type { createPdfDocumentAst } from './pdfDocumentAst.js';

type PdfAst = ReturnType<typeof createPdfDocumentAst>;
type PdfRef = { kind: 'ref'; objectNumber: number; generationNumber: number };
type Operation = NonNullable<NonNullable<ReturnType<typeof readPdfAstOperation>>['operation']>;

function integer(value: unknown, label: string, minimum: number, maximum = Number.MAX_SAFE_INTEGER): number {
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < minimum || value > maximum) {
    throw new RangeError(label + '无效');
  }
  return value;
}

function previewValue(value: unknown, depth = 0): unknown {
  if (typeof value === 'string') return value.length > 200 ? { value: value.slice(0, 200), length: value.length } : value;
  if (!value || typeof value !== 'object') return value;
  if (Buffer.isBuffer(value)) return { bytes: value.length };
  if (isPdfRef(value)) return value;
  if (depth === 3) return { truncated: true };
  if (isList(value)) {
    const items = value.slice(0, 16).map(item => previewValue(item, depth + 1));
    return value.length > items.length ? { items, length: value.length } : items;
  }
  if (isPdfStream(value)) {
    const stream = value;
    return { kind: 'stream', dictionary: previewValue(stream.dict, depth + 1), bytes: stream.data.length };
  }
  if (isPdfDict(value)) {
    const entries = Object.entries((value).entries);
    return {
      kind: 'dict',
      entries: Object.fromEntries(entries.slice(0, 12).map(([key, item]) => [key, previewValue(item, depth + 1)])),
      ...(entries.length > 12 ? { entryCount: entries.length } : {}),
    };
  }
  const named = object(value);
  return { kind: named.kind, value: typeof named.value === 'string' ? previewValue(named.value) : undefined };
}

// Paths stay within one object. An indirect reference must be queried explicitly,
// so a cyclic document cannot cause unbounded recursive expansion.
type PdfExpansion = {
  section?:{path:unknown[];kind:string;offset:number;total:number;items:unknown;truncated:boolean};
  complete?:boolean;
  nextOffset?:number;
};
function expand(value:PdfValue | undefined, request:Record<string,unknown>, changed?:boolean):PdfExpansion {
  if (request.path===undefined) return {};
  const rawPath: readonly unknown[] | undefined=isList(request.path) ? request.path : undefined;
  if (!rawPath || rawPath.length>16 || !rawPath.every((key): key is string | number =>
    typeof key==='string' ? key.length<=512 : typeof key==='number' && Number.isSafeInteger(key) && key>=0))
    throw new RangeError('PDF 节点展开路径无效');
  const path=[...rawPath];
  let entry:PdfValue | Buffer | undefined=value;
  const missing=()=>{ throw new RangeError('PDF 节点展开路径不存在'); };
  for (const key of path) {
    if (isPdfStream(entry)) {
      if (key==='dictionary') entry=entry.dict;
      else if (key==='data') {
        if (changed) throw new Error('修改后的数据尚未编译，请用 content-stream 读取当前指令');
        entry=entry.data;
      } else missing();
    } else if (isPdfDict(entry) && typeof key==='string' && Object.hasOwn(entry.entries,key)) {
      entry=entry.entries[key];
    } else if (isList(entry) && typeof key==='number' && key<entry.length) entry=entry[key];
    else missing();
  }
  const offset=integer(request.offset??0,'节点起点',0);
  const limit=integer(request.limit??100,'节点数量',1,100);
  const page=(kind:string,total:number,items:unknown)=>{
    if (offset>total) throw new RangeError('PDF 节点起点越界');
    const next=offset+limit;
    return {section:{path,kind,offset,total,items,truncated:next<total},complete:next>=total,
      ...(next<total ? {nextOffset:next} : {})};
  };
  if (entry===null) return page('null',1,offset===0?[null]:[]);
  if (entry===undefined) return page('unreadable',0,[]);
  if (typeof entry==='string') return page('string',entry.length,entry.slice(offset,offset+limit));
  if (Buffer.isBuffer(entry)) return page('bytes',entry.length,Array.from(entry.subarray(offset,offset+limit)));
  if (isPdfStream(entry)) return page('stream',2,['dictionary','data'].slice(offset,offset+limit));
  if (isPdfDict(entry)) {
    const keys=Object.keys(entry.entries);
    return page('dict',keys.length,keys.slice(offset,offset+limit).map(key=>({key,value:previewValue(entry.entries[key],2)})));
  }
  if (isList(entry)) return page('array',entry.length,entry.slice(offset,offset+limit).map(item=>previewValue(item,2)));
  return page(typeof entry==='object' ? entry.kind : typeof entry,1,offset===0?[previewValue(entry)]:[]);
}

// Raw inspection can locate any instruction. Only an actual, unique editable
// text run can confer a writable target, including when looking up by node ID.
function textTargets(ast:PdfAst,ref:PdfRef,options:Options) {
  let allowed:Map<string,import('../pdfTypes.js').PdfTextEditTarget>|undefined;
  return (nodeId:string,operand:number)=>{
    if (!allowed) {
      allowed=new Map<string, import('../pdfTypes.js').PdfTextEditTarget>();
      if (options.readOnly) return undefined;
      const pages=ast.pages.flatMap((entry,index:number)=>{
        const raw=entry.dict.entries.Contents;
        const value=ast.model.resolve(raw);
        return (isList(value) ? value : [raw]).filter(r=>isPdfRef(r) &&
          r.objectNumber===ref.objectNumber && r.generationNumber===ref.generationNumber).map(()=>index+1);
      });
      if (pages.length!==1) return undefined;
      try {
        const result=readPdfSemanticAst(ast,{scope:'selection',page:pages[0]},options);
        if ('pages' in result) for (const run of result.pages?.[0]?.textItems ?? []) {
          const target=run.editTarget;
          if (target && target.streamObjectNumber===ref.objectNumber &&
            target.streamGenerationNumber===ref.generationNumber)
            allowed.set(String(target.nodeId)+'/'+String(target.textOperandIndex),target);
        }
      } catch {
        options.signal?.throwIfAborted();
        // A damaged page can still be inspected as syntax.
        return undefined;
      }
    }
    return allowed.get(nodeId+'/'+operand);
  };
}

function inspectOperation(operation: Operation, index: number, ast: PdfAst, editable:ReturnType<typeof textTargets>) {
  const { operator, operands, meta, sourceSpan } = operation;
  const base = { documentId: ast.documentId, revision: ast.revision, nodeId: meta.nodeId };
  const last = operands.at(-1);
  const textCount = operator === 'TJ' && isList(last)
    ? last.filter(item => typeof item === 'string').length
    : (operator === 'Tj' || operator === "'" || operator === '"') && typeof last === 'string' ? 1 : 0;
  // Return the exact target issued for this revision and operand. Recreating
  // it from the handle drops the stream generation and operator position.
  const restriction=operation.fragments?'continued-stream':operation.operandSources?'split-operands':undefined;
  const targets=restriction ? [] : Array.from({length:textCount},(_,textOperandIndex)=>editable(meta.nodeId,textOperandIndex))
    .filter(target=>target!==undefined);
  return {
    index,
    nodeId: meta.nodeId, handle:base,
    operator,
    operands: previewValue(operands),
    sourceSpan,
    ...(operation.operandSources ? {operandSources:operation.operandSources} : {}),
    ...(operation.fragments ? {fragments:operation.fragments} : {}),
    ...(restriction ? {readOnly:true,reason:restriction} : {}),
    ...(!textCount ? {} : {
      textOperands: textCount,
      ...(targets.length ? {editTarget:targets[0]} : {readOnly:true,reason:restriction??'no-editable-native-run'}),
      ...(textCount > 1 && targets.length ? {editTargets:targets} : {}),
    }),
  };
}

function inspectPage(ast: PdfAst, page: number) {
  const entry = itemAt(ast.pages, page - 1);
  const raw = entry.dict.entries.Contents;
  const contents = ast.model.resolve(raw);
  return {
    page, pageId:entry.meta.nodeId, nodeId: entry.meta.nodeId, ref: entry.pageRef, ...pdfPageViewportSize(entry),
    coordinates:{origin:'bottom-left',unit:'pt',userToPage:pdfPageUserSpaceTransform(entry),
      pageToUser:pdfPageToUserTransform(entry)},
    handle:{documentId:ast.documentId,revision:ast.revision,nodeId:entry.meta.nodeId},
    boxes:Object.fromEntries((['mediaBox','cropBox','bleedBox','trimBox','artBox'] as const).map(key=>{
      const name=({mediaBox:'MediaBox',cropBox:'CropBox',bleedBox:'BleedBox',trimBox:'TrimBox',artBox:'ArtBox'} as const)[key];
      const source=entry.inheritance.attributes[name];
      const kind=source.defaultFrom || source.objectType==='default' ? 'default' : source.inherited ? 'inherited':'explicit';
      return [name,{rect:entry[key],kind,source}];
    })),
    viewport:'CropBox',paper:'MediaBox',rotation:entry.rotation,userUnit:entry.userUnit,
    streams: (isList(contents) ? contents : [raw]).filter(isPdfRef),
    resources: previewValue(entry.dict.entries.Resources ?? entry.resources),
  };
}

function pendingContent(value: PdfValue): PdfStreamValue {
  if (!isPdfStream(value)) throw new Error('Missing stream for a pending PDF content edit');
  const {Length, Filter, DecodeParms, DP, F, FFilter, FDecodeParms, DL, ...entries}=value.dict.entries;
  return {...value, dict:{kind:'dict', entries}};
}

function inspectObject(ast: PdfAst, ref: PdfRef) {
  const object = ast.objectNodes.get(objectKey(ref.objectNumber, ref.generationNumber));
  if (!object) throw new RangeError('PDF 对象不存在或已失效');
  const changed = ast.contentStreams.get(objectKey(ref.objectNumber,ref.generationNumber));
  return { ref, nodeId: object.meta.nodeId,
    handle:{documentId:ast.documentId,revision:ast.revision,nodeId:object.meta.nodeId}, source: object.meta.sourceAnchor,
    value: changed ? { kind:'stream', encodedLength:'pending', operations:changed.nodes.length,
      dictionary:previewValue(pendingContent(object.value).dict) } : previewValue(object.value) };
}

type Options = { filePath?:string; environmentBonds?:PdfEnvironment; signal?:Pick<AbortSignal,'throwIfAborted'>; readOnly?:boolean; access?:PdfReadAccess; bindAttachment?:AttachmentBinding; hitContext?:PdfObjectHitContext };

function authorizePdfAgentAst(ast: PdfAst, options: Options, policyOnly=false) {
  assertPdfDocumentAst(ast);
  options.signal?.throwIfAborted();
  // Callers can reduce permissions but cannot grant more than the authenticated AST allows.
  const actual = summarizePdfAccess(ast.model);
  if (!actual && (ast.model.security.encrypted || ast.model.trailer.entries.Encrypt !== undefined)) {
    if (ast.model.security.publicKeyHandler) throw new PdfCertificateRequired();
    throw new PdfPasswordRequired();
  }
  if (policyOnly && actual?.copy===false) return actual;
  if (actual?.copy === false || options.access?.copy === false)
    throw new Error('当前 PDF 的用户权限不允许读取文档内容。');
  return actual;
}

// Signatures cover the original immutable byte ranges bound to the AST. Do
// not serialize the live tree or assign a prior signature to later AST edits.
export async function readPdfAgentSignatures(ast:PdfAst, value:unknown, options:Options & {signal?:AbortSignal}) {
  const actual=authorizePdfAgentAst(ast,options);
  const request=record(value,'PDF 签名读取范围');
  if (request.scope!=='signatures' || Object.keys(request).some(k=>!['scope','offset','limit','maxBytes','timeoutMs'].includes(k)))
    throw new Error('请按文档查询 PDF 签名，不能指定编辑目标、信任根或网络服务');
  const budget=pdfQueryBudget(request,options.signal,ast);
  const offset=integer(request.offset ?? 0,'签名起点',0);
  const limit=integer(request.limit ?? 20,'签名数量',1,100);
  const {inspectPdfSignatures}=await import('./pdfSignatureInspection.js');
  budget.signal.throwIfAborted();
  const report=await inspectPdfSignatures(ast.baseModel,{signal:budget.signal});
  const items=report.entries.slice(offset,offset+limit);
  return budget.finish({scope:'signatures',documentId:ast.documentId,revision:ast.revision,
    ...(actual?{protectedSource:true}:{}),source:{sha256:ast.source.digest,kind:'ast-base',
      hasSubsequentEdits:ast.meta.dirtyState!=='clean'},
    network:'offline',revisions:report.revisions,embeddedValidationMaterial:!!report.validationStore,
    total:report.entries.length,items,...(offset+limit<report.entries.length?{nextOffset:offset+limit}:{})},true);
}

// The set is independent of the file. Do not enumerate native nodes,
// attachment names, signatures, page counts or even the document digest
// when an authenticated source disallows copying.
const protectedScopes=[
  'overview','page','selection','text','search','objects','annotations','fields','outline',
  'attachments','paragraphs','tables','node','content-stream','object','diagnostics','compilation',
  'ocr-candidates','signatures','layers','text-sources',
];
function restrictedReadPolicy(ast:PdfAst,request:Record<string,unknown>,options:Options) {
  if (Object.keys(request).some(key=>!['scope','offset','limit','maxBytes','timeoutMs'].includes(key)))
    throw new Error('受限 PDF 只提供权限摘要，不能指定内容、对象或编辑目标。');
  const budget=pdfQueryBudget(request,options.signal,ast);
  const offset=integer(request.offset??0,'权限起点',0,protectedScopes.length);
  const limit=integer(request.limit??40,'权限数量',1,100);
  const items=protectedScopes.slice(offset,offset+limit).map(feature=>({
    feature,operation:'document_read',query:'denied',reasonCode:'pdf-copy-restricted',
    reason:'文档禁止复制，不提供该范围的内容或对象信息。',
  }));
  return budget.finish({scope:'capabilities',protectedSource:true,policyOnly:true,items,offset,
    ...(offset+items.length<protectedScopes.length?{nextOffset:offset+items.length}:{})},true);
}

export function readPdfAgentAst(ast: PdfAst, value: unknown, options: Options = {}) {
  const request = record(value, 'PDF AST 读取范围');
  const actual=authorizePdfAgentAst(ast,options,request.scope==='capabilities');
  if (actual?.copy===false) return restrictedReadPolicy(ast,request,options);
  const readOnly = options.readOnly || ast.source.ending?.incompleteAt !== undefined
    || actual?.modify === false || options.access?.modify === false;
  const layerQuery=request.layerMode!==undefined || request.layerVisibility!==undefined;
  if(request.layerMode!==undefined && request.layerMode!=='visible' && request.layerMode!=='all') throw new Error('PDF 图层范围无效');
  if (layerQuery && (!['text','objects'].includes(String(request.scope)) || request.editHints===true))
    throw new Error('显式图层只支持只读的 PDF 文字和对象查询');
  const budget = pdfQueryBudget(request, options.signal, ast);
  if (request.streamIndex!==undefined && (request.scope!=='content-stream' || request.page===undefined))
    throw new Error('内容流出现序号需要同时指定页面');
  let selector=request;
  if(request.handle!==undefined) {
    const handle=record(request.handle,'PDF 节点句柄');
    if(request.scope!=='node' || (request.nodeId!==undefined && request.nodeId!==handle.nodeId))
      throw new Error('PDF 节点句柄与查询范围不符');
    if(handle.documentId!==ast.documentId || handle.revision!==ast.revision)
      throw new Error('PDF 节点句柄已失效，请重新定位');
    selector={...request,nodeId:handle.nodeId};
  }
  if ((request.point!==undefined || request.intent!==undefined) &&
      ((request.scope!=='page' && request.scope!=='selection' && !(request.scope==='objects' && request.intent===undefined))
      || !isList(request.point) || request.point.length!==2 || !request.point.every(Number.isFinite)))
    throw new Error('请为 PDF 页面指定有效的点坐标');
  if ((request.measurePath!==undefined || request.measureKind!==undefined) &&
      (request.scope!=='page' || request.measurePath===undefined)) throw new Error('请为 PDF 页面指定测量路径');
  const projectedReadOnly=readOnly || layerQuery;
  const result = query(ast, selector, {...options, signal:budget.signal, readOnly:projectedReadOnly, ...optionalField('access', actual)});
  return budget.finish(actual ? {...result,protectedSource:true} : result, projectedReadOnly);
}

function query(ast: PdfAst, value: unknown, options: Options) {
  const request = record(value, 'PDF AST 读取范围');
  const { model, documentId, revision } = ast;
  const identity = { documentId, revision };
  const scope = request.scope;
  if (request.path!==undefined && scope!=='object' && scope!=='node') throw new Error('请按 PDF 原生节点或对象展开');
  function inspect(ref:PdfRef) {
    const object=inspectObject(ast,ref);
    if (request.path===undefined) return {object};
    const key=objectKey(ref.objectNumber,ref.generationNumber);
    const node=ast.objectNodes.get(key);
    if (!node) throw new Error('PDF object was not found');
    const current=node.value;
    const changed=ast.contentStreams.has(key);
    const data=changed ? pendingContent(current) : current;
    const expansion=expand(data,request,changed);
    const section=expansion.section;
    if (section?.kind==='bytes' && section.path.length===1 && section.path[0]==='data'
        && isPdfStream(current) && isList(section.items)) {
      const start=section.offset,end=start+section.items.length;
      const span=current.source?.dataSpan;
      const physical=node.meta.dirtyState==='clean' && !ast.model.security.encrypted && span
        && span.endOffset-span.startOffset===section.total;
      return {object,...expansion,section:{...section,source:{space:'encoded-stream',start,end,
        ...(physical?{fileSpan:{start:span.startOffset+start,end:span.startOffset+end}}:{})}}};
    }
    return {object,...expansion};
  }
  if (scope==='ocr-candidates') {
    const page=integer(request.page ?? 1,'PDF 页码',1,ast.pages.length);
    const offset=integer(request.offset ?? 0,'识别行起点',0);
    const limit=integer(request.limit ?? 40,'识别行数量',1,100);
    return {...identity,scope,...readOcrCandidates(ast,page,request.candidateId,offset,limit)};
  }
  if (scope === 'compilation') {
    if (request.mode!==undefined && request.mode!=='full' && request.mode!=='incremental') throw new Error('PDF 编译模式无效');
    if(request.inventory!==undefined && typeof request.inventory!=='boolean') throw new Error('PDF 对象清单选项无效');
    const {objects,...plan}=planPdfCompilation(ast,request.mode,'save',request.inventory===true);
    const offset=integer(request.offset ?? 0,'对象起点',0);
    const limit=integer(request.limit ?? 40,'对象数量',1,100);
    return {...plan,scope,objects:objects.slice(offset,offset+limit),total:objects.length,
      ...(offset+limit<objects.length ? {nextOffset:offset+limit} : {})};
  }
  if (scope==='capabilities') {
    const offset=integer(request.offset??0,'受限对象起点',0);
    const limit=integer(request.limit??40,'受限对象数量',1,100);
    return {...identity,scope,...restrictedPdfObjects(ast,offset,limit,options)};
  }
  if (scope === 'overview') {
    const { headerVersion, catalogVersion, versionSource, effectiveVersion } = pdfVersionDeclarations(model);
    const {pageLabels} = extractPdfPageLabels(model);
    const offset = integer(request.offset ?? 0, '页面起点', 0, ast.pages.length);
    const limit = request.limit === undefined ? ast.pages.length : integer(request.limit, '页面数量', 1, 100);
    return {
      ...(offset + limit < ast.pages.length ? {nextOffset:offset + limit} : {}),
      capabilities:{ read:true, edit:!options.readOnly },
      permissions:options.access ?? {encrypted:false},
      pages:ast.pages.slice(offset,offset+limit).map((entry:{meta:{nodeId:string}},index:number)=>({page:offset+index+1,
        pageId:entry.meta.nodeId,
        label:pageLabels[offset+index]?.label ?? String(offset+index+1)})),
      ...identity, scope, format: 'pdf',
      version: effectiveVersion,
      syntax:{headerVersion,catalogVersion,versionSource,
        ending:ast.source.ending,revisionCount:model.xref.revisions.length,
        repairs:{xref:ast.source.crossReferenceRepairs,pages:ast.source.pageTreeRepairs}},
      pageCount: ast.pages.length,
      objectCount: ast.objectNodes.size,
      root: model.trailer.entries.Root,
      diagnostics: publicPdfDiagnostics(ast,ast.diagnostics.slice(0,20),options.signal),
      diagnosticCount: ast.diagnostics.length,
    };
  }
  if (scope === 'page' || (scope==='selection' && request.point!==undefined)) {
    const {pageLabels}=extractPdfPageLabels(model);
    if (request.lastPage!==undefined) throw new Error('PDF 页面查询只允许指定一页。');
    const numbers=request.pageId!==undefined || request.label!==undefined
      ? selectPdfPages(ast,pageLabels,request) : [integer(request.page,'PDF 页码',1,ast.pages.length)];
    if (numbers.length!==1) throw new Error('PDF 页标签对应多页，请使用页号或页面 ID。');
    const page=itemAt(numbers, 0);
    const projected=request.point===undefined ? undefined : readPdfSemanticAst(ast,
      {scope:'selection',page,point:request.point,space:request.space,intent:request.intent,order:'drawing'},options);
    const selected=itemAt(ast.pages, page-1);
    if (scope==='selection') {
      if (!projected || !('hit' in projected) || !projected.hit) throw new Error('无法查询 PDF 点选目标。');
      return {...identity,scope,page,pageId:selected.meta.nodeId,hit:projected.hit};
    }
    const viewports=readPdfPageMeasurements(ast.model,selected.dict);
    const decorations=readPdfPageDecorations(ast.model,selected);
    return { ...identity, scope, ...inspectPage(ast, page),label:pageLabels[page-1]?.label??String(page),
      ...(viewports.length ? {measurements:viewports} : {}),
      ...(decorations.length?{decorations}:{}),
      ...(request.measurePath!==undefined ? {measurement:measurePdfPagePath(ast.model,selected,request)} : {}),
      ...(projected && 'hit' in projected && projected.hit ? {hit:projected.hit}:{}) };
  }
  if (scope === 'node') {
    if (typeof request.nodeId !== 'string' || request.nodeId.length > 512) throw new TypeError('PDF 节点 ID 无效');
    const object = /^pdf:object:(\d+):(\d+)$/u.exec(request.nodeId);
    if (object) {
      const {object:node,...section}=inspect({kind:'ref',objectNumber:Number(object[1]),generationNumber:Number(object[2])});
      return {...identity,scope,node,...section};
    }
    const pageIndex = ast.pages.findIndex((page: { meta: { nodeId: string } }) => page.meta.nodeId === request.nodeId);
    if (pageIndex >= 0) return { ...identity, scope, node: inspectPage(ast, pageIndex + 1),
      ...expand(itemAt(ast.pages, pageIndex).dict,request) };
    const result = readPdfAstOperation(ast, request.nodeId,options.signal);
    if (!result?.operation) throw new RangeError('PDF 内容流节点不存在或已失效');
    return { ...identity, scope, ref: result.ref, node: inspectOperation(result.operation, result.operatorIndex, ast,textTargets(ast,result.ref,options)),
      ...expand([...result.operation.operands],request) };
  }
  if (scope !== 'content-stream' && scope !== 'object') {
    const result=readPdfSemanticAst(ast,request,options);
    if(request.tableBoundaries===true){
      if(scope!=='tables'||request.tableId!==undefined||request.tableColumn!==undefined||request.tableRow!==undefined||
         request.rect!==undefined||request.nodeId!==undefined||request.pages!==undefined)
        throw new Error('推断边界只允许读取单页完整表格。');
      return {...identity,scope,...result,boundaries:pdfTableBoundaryReview(ast,request.page,options)};
    }
    if (scope==='diagnostics' && 'items' in result) return {...identity,scope,...result,
      items:publicPdfDiagnostics(ast,result.items.map(readDiagnostic),options.signal)};
    return {...identity,scope,...result};
  }
  const ref: PdfRef = {
    kind: 'ref',
    objectNumber: integer(request.objectNumber, 'PDF 对象号', 1),
    generationNumber: integer(request.generationNumber ?? 0, 'PDF 对象代号', 0, 65535),
  };
  if (scope === 'object') {
    const {object,...section}=inspect(ref);
    return {...identity,scope,...object,...section};
  }
  const offset = integer(request.offset ?? 0, '操作起点', 0);
  const limit = integer(request.limit ?? 40, '操作数量', 1, 100);
  let streamIndex:number|undefined;
  if (request.page !== undefined) {
    const page = itemAt(ast.pages, integer(request.page,'PDF 页码',1,ast.pages.length)-1);
    const raw = page.dict.entries.Contents;
    const resolved = model.resolve(raw);
    const refs = isList(resolved) ? resolved : [raw];
    const indexes = refs.flatMap((entry,index)=>isPdfRef(entry) && entry.objectNumber===ref.objectNumber &&
      entry.generationNumber===ref.generationNumber ? [index] : []);
    if (request.streamIndex!==undefined) {
      streamIndex=integer(request.streamIndex,'内容流出现序号',0,refs.length-1);
      if (!indexes.includes(streamIndex)) throw new Error('页面内容流出现序号与引用不匹配');
    } else {
      if (indexes.length!==1) throw new Error('页面中找不到唯一的 PDF 内容流');
      streamIndex=indexes[0];
    }
  }
  const stream=streamIndex===undefined ? readPdfAstContentStream(ast, ref)
    : readPdfPageContentMember(ast,Number(request.page),streamIndex,options.signal);
  if (!stream) throw new RangeError('PDF 内容流不存在或不能解析');
  const nodes = stream.nodes;
  const writable=textTargets(ast,ref,options);
  return {
    ...identity, scope, ref, total: nodes.length, offset, complete:offset+limit>=nodes.length && !stream.opaque, opaque: stream.opaque,
    ...(streamIndex===undefined ? {} : {page:request.page,streamIndex}),
    ...(stream.continued ? {continued:true,readOnly:true} : {}),
    ...(stream.trailingOperandCount ? {trailingOperandCount:stream.trailingOperandCount,trailingSpan:stream.trailingSpan} : {}),
    ...publicContentDiagnostics(stream),
    nodes: nodes.slice(offset, offset + limit).map((operation, index) => inspectOperation(operation, offset + index, ast,writable)),
    ...(offset + limit < nodes.length ? { nextOffset: offset + limit } : {}),
  };
}

const diagnosticRef = shape({objectNumber:finite,generationNumber:finite});
const readDiagnostic = reader(shape({code:text,ref:optional(diagnosticRef),ownerRef:optional(diagnosticRef),path:optional(strings)}),'PDF 诊断');
