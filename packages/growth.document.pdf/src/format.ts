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
import { omitUndefined, optionalField, finite, itemAt, isList, isObject, strings } from '@mokrew/contracts/field-values';
import { isBox } from '@mokrew/contracts/pdf-values';
import type { Pdf2DocumentEditCommand } from './engine/pdfRuntime/pdfTypes.js';
import { displayGeometry,displayRequest,PdfDisplayCache,pdfDisplayProfiles,type PdfDisplayProfile,type Tile } from './pdf-display.js';
import { pdfTextImpact } from './engine/pdfRuntime/editing/pdfTextClearance.js';
import { createHash, randomUUID } from 'node:crypto';
import { record } from '@mokrew/contracts/schema';
import type { CanvasEnvironment, FileEnvironment, ProcessEnvironment } from '@mokrew/contracts/environment';
import { readPdfRenderResources, replacePdfImageUrls } from '@mokrew/document/canvas/images';
import { DocumentDevice, NativeFormat, resourceUrl } from '@mokrew/document/native';
import { protectPdfPassword, removePdfPassword } from './engine/pdfRuntime/document/pdfPasswordProtection.js';
import { protectPdfCertificates } from './engine/pdfRuntime/document/pdfPublicKeyProtection.js';
import type { PdfProtectionSettings } from '@mokrew/contracts/document-engine';
import type { FormatDriver } from '@mokrew/document/native';
import { release as osRelease } from 'node:os';
import { imagePlacements } from './engine/pdfRuntime/document/pdfOcrGeometry.js';
import { batchProposals, attachOcrCandidates,batchOcrPages,dropOcrCandidate } from './engine/pdfRuntime/document/pdfOcrCandidates.js';
import { imageRecognition } from '@mokrew/document/canvas/image-recognition';
import { prepareOcrInput } from './ocr-input.js';
import { readPdfPageGeometry, pdfPageUserSpaceTransform } from './engine/pdfRuntime/geometry/pdfPageGeometry.js';
import { createPdfCleanCopy, pdfCleanCopyOptions } from './engine/pdfRuntime/editing/pdfCleanCopy.js';
import { compilePdfDocumentAst, materializePdfDocumentAst, planPdfCompilation } from './engine/pdfRuntime/document/pdfDocumentCompiler.js';
import { inspectRedactedImageStreams, planPdfContentRedaction, verifyRedactedPage, pdfTextRedactionOptions } from './engine/pdfRuntime/editing/pdfRedactedCopy.js';
import { countPdfSignatures } from './engine/pdfRuntime/editing/pdfSignatureEditingPolicy.js';
import { previewPdfFormImport } from './engine/pdfRuntime/editing/pdfFormInterchange.js';
import { paintRedactionLabel, redactionLabelWriter } from './redaction-preview.js';
import { planPdfRedactionAppearancePreview } from './engine/pdfRuntime/editing/pdfRedactionAppearancePreview.js';
import { editableOcrColors, editableOcrGlyphs } from './ocr-editable.js';
import { pdfOcrCoverage, pdfRegionText, removeRecognizedNativeText } from './ocr-native-text.js';
import { planPdfOcrBlockEdit, planPdfOcrPages, transformPdfOcrBox } from './engine/pdfRuntime/editing/pdfOcrTextLayer.js';
import { scanFilter } from './scan-filters.js';
import { exportScanImages, scanCommands, pdfPngDensity, pdfJpegDensity } from './scan-pages.js';
import { capturedPage, comparePdfPages, tokenizePdfComparison } from './compare.js';
import type { CapturedPdfPage } from './compare.js';
import { pdfExternalXrefRequiredCode, pdfPasswordRequiredCode } from '@mokrew/contracts/pdf-protection';
import type { OpenDocument } from '@mokrew/contracts/document-engine';
import { loadProtectedPdfForReading, pdfActionPolicy, pdfProtectionDetails, summarizePdfAccess } from './engine/pdfRuntime/document/pdfDocumentAccess.js';
import type { PdfDocumentModel } from './engine/pdfRuntime/document/pdfDocumentModel.js';
import { assertPdfDocumentAst, type PdfDocumentAst } from './engine/pdfRuntime/document/pdfDocumentAst.js';
import { inspectSelectedPdfProfile } from './engine/pdfRuntime/document/pdfSelectedProfileInspection.js';
import { selectPdfProofProfile } from './engine/pdfRuntime/document/pdfProofProfile.js';
import { pdfOverprintProof,plateCommands } from './overprint-proof.js';
import { readPdfAttachmentResource, readPdfAttachmentThumbnail } from './engine/pdfRuntime/document/pdfAttachmentStructure.js';
import { attachmentResources, bindPdfPreviewAttachments } from './engine/pdfRuntime/document/pdfAttachmentResources.js';
import { readPdfCollectionFolderThumbnail } from './engine/pdfRuntime/document/pdfAttachmentCollection.js';
import { readPdfEmbeddedMediaResource } from './engine/pdfRuntime/document/pdfSpecialAnnotationStructure.js';
import { readPdfAlternatePresentation } from './engine/pdfRuntime/document/pdfAlternatePresentation.js';
import type { pdfFastWebCopy } from './fast-web-copy.js';
import type { pdfConformanceCopy } from './pdf-conformance-copy.js';
import { pdfEditorIntent } from './engine/pdfRuntime/editing/pdfDocumentEditor.js';

type PdfAst = PdfDocumentAst;

// These hooks are supplied by the local document provider. The reference
// provider may differ, so validate its projection before comparing pages.
function isPublisher(value: unknown): value is (bytes: Uint8Array) => void {
  return typeof value === 'function';
}
function isOfficeReader(value: unknown): value is (reader: NativeFormat) => void {
  return typeof value === 'function';
}
function isReference(value: unknown): value is (page?: number, plan?: boolean) => unknown {
  return typeof value === 'function';
}

function sessionAst(ast:unknown) {
  if (ast===undefined) return;
  assertPdfDocumentAst(ast);
  return ast;
}

// These views would republish PDF object bytes outside the signed byte ranges.
// Keep signature inspection, the compatible incremental save and read-only proofs available.
const rewrittenCopies=new Set([
  'ocr-layer-copy','watermark-copy','compressed-copy','form-fields-copy','annotation-flatten-copy','clean-copy','page-copy','resource-cleanup-copy','resource-cleanup-options',
  'fast-web-copy','fast-web-options','conformance-copy','conformance-copy-options',
  'text-redaction-options','text-redacted-copy','content-redacted-copy','redaction-plan',
]);

function tableNotice(issue:{page:number;id:string;code:string}) {
  const {candidateRect,parts,reason}=record(issue);
  const rectangles=[candidateRect,...(isList(parts)?parts.map(part=>record(part).rect):[])]
    .filter((value):value is number[]=>isList(value) && value.length===4 && value.every(Number.isFinite));
  const rect=rectangles.length ? [0,1,2,3].map(i=>rectangles.reduce((edge,r)=>i<2?
    Math.min(edge,itemAt(r, i)):Math.max(edge,itemAt(r, i)),itemAt(itemAt(rectangles, 0), i))) : undefined;
  return {page:issue.page,id:issue.id,code:issue.code,reason:typeof reason==='string'?reason:undefined,rect};
}

class PdfFormat extends NativeFormat {
  constructor(driver:FormatDriver,private readonly readTree:(document:OpenDocument)=>Promise<PdfAst>) {
    super('pdf',driver);
  }
  async protectPdf(id:string,plan:PdfProtectionSettings) {
    const {source,native}=this.get(id);
    const ast=native ? sessionAst(native.ast?.()) : await this.readTree(source);
    if (!ast) throw new Error('当前 PDF AST 不可用，请重新打开');
    if (this.get(id).source!==source) throw new Error('PDF 已更换，请重新选择保护设置');
    if (plan.method==='remove-password') return removePdfPassword(ast,plan.currentPassword);
    return plan.method==='certificate' ? protectPdfCertificates(ast,plan) : protectPdfPassword(ast,plan);
  }
}

export function create(drawing: CanvasEnvironment, files: Pick<FileEnvironment, 'existsSync' | 'readFileSync'>,
  processes: Pick<ProcessEnvironment, 'spawn'>, fastWeb?:ReturnType<typeof pdfFastWebCopy>,
  conformance?:ReturnType<typeof pdfConformanceCopy>, profiles:readonly PdfDisplayProfile[]=[]) {
  const displayProfiles=pdfDisplayProfiles(profiles);
  const engineOptions = { clock:{now:()=>new Date()}, environmentBonds: {
    requireById: (id: string) => {
      if (id === 'mokrew.trait.environment.filesystem') return files;
      return undefined;
    },
  } };
  const protectedModels = new WeakMap<OpenDocument, NonNullable<ReturnType<typeof loadProtectedPdfForReading>>>();
  const readOnlyTrees = new WeakMap<OpenDocument, PdfAst>();
  // A mark's page and object numbers survive edits that change its covered content.
  // Bind choices to the precise immutable source on which the user reviewed them.
  const redactionSources = new WeakMap<PdfAst, string>();
  function assetPrefix(held:PdfAst) {
    const identity=createHash('sha256').update(JSON.stringify([held.documentId,held.source.digest])).digest('base64url');
    return 'pdf-revision:'+held.revision+':'+identity+':';
  }
  async function readOnlyTree(source:OpenDocument) {
    const {createPdfDocumentAst,parsePdfDocumentAst}=await import('./engine/pdfRuntime/document/pdfDocumentAst.js');
    let tree = readOnlyTrees.get(source);
    if (!tree) {
      const model = signedModels.get(source) ?? protectedModels.get(source);
      const options = { documentId:source.pdfInstance ?? source.id, repairPageTree:false };
      tree = model ? createPdfDocumentAst(model,options)
        : parsePdfDocumentAst(source.bytes,{ ...options, ...optionalField('externalXrefFiles', source.pdfExternalXrefFiles) });
      readOnlyTrees.set(source,tree);
    }
    return tree;
  }
  const displayCache=new PdfDisplayCache();
  const signedModels = new WeakMap<OpenDocument, NonNullable<ReturnType<typeof loadProtectedPdfForReading>>>();
  const ocr = imageRecognition(processes.spawn, files.existsSync);
  async function raster(content: Record<string, unknown>, resource: (id: string) => Promise<{ bytes: Uint8Array; mimeType: string } | undefined>,
    signal: AbortSignal, maxDimension: number, maxScale: number, whitePaper = false, rasterTile?:Tile) {
    const page = isList(content.pages) ? record(content.pages[0], 'PDF 页面') : {};
    if (typeof page.width !== 'number' || typeof page.height !== 'number') throw new Error('PDF 页面不可用');
    const [{ createCanvas, Image }, { renderPdfPageToCanvas }] = await Promise.all([
      drawing.context(), import('@mokrew/document/canvas/pdfCanvasDevice'),
    ]);
    const canvas = createCanvas(1, 1);
    const prepared = await replacePdfImageUrls(page, async name => {
      const image = await resource(name);
      if (!image) throw new Error('找不到文档资源');
      return 'data:' + image.mimeType + ';base64,' + Buffer.from(image.bytes).toString('base64');
    });
    signal.throwIfAborted();
    const scale = Math.min(maxScale, maxDimension / Math.max(page.width, page.height));
    await renderPdfPageToCanvas({
      canvas,
        page: prepared,
        renderResources: readPdfRenderResources(content.renderResources), scale, signal, ...(rasterTile !== undefined && { rasterTile }),
      browserRuntime: { window: { Image, DOMException }, document: { createElement: () => createCanvas(1, 1) } },
    });
    if (whitePaper) {
      const context = canvas.getContext('2d');
      context.save();
      context.setTransform(1, 0, 0, 1, 0, 0);
      context.globalCompositeOperation = 'destination-over';
      context.fillStyle = '#ffffff';
      context.fillRect(0, 0, canvas.width, canvas.height);
      context.restore();
    }
    return { canvas, page, createCanvas, width: page.width, height: page.height };
  }
  const driver:FormatDriver={
    ...(drawing instanceof DocumentDevice ? { device: drawing } : {}),
    policy: displayProfiles.policy,
    originalIfUnchanged: true,
    async open(source) {
      const { name, bytes, password, pdfRecipient, pdfExternalXrefFiles } = source;
      delete source.pdfRecipient;
      const engine = await import('./engine/pdfRuntime/editing/pdfDocumentSession.js');
      if (pdfRecipient) {
        if (pdfExternalXrefFiles?.size) throw new Error('带外部交叉引用流的 PDF 暂不支持证书解锁。');
        const { model, native, signed } = await engine.openPdf2CertificateProtectedSession(name, bytes, pdfRecipient, { ...engineOptions, documentId:source.pdfInstance ?? source.id });
        if (native) return native;
        protectedModels.set(source, model);
        if (signed) signedModels.set(source, model);
        return;
      }
      try {
        return engine.createPdf2DocumentSession(name, bytes, {...engineOptions, documentId:source.pdfInstance ?? source.id, ...(password !== undefined && { password }),
          ...optionalField('externalXrefFiles', pdfExternalXrefFiles)});
      }
      catch (error) {
        if (!Buffer.from(bytes).includes(Buffer.from('%PDF-'))) throw error;
        if (pdfExternalXrefFiles?.size || error instanceof Error && 'code' in error
          && (error.code === pdfPasswordRequiredCode || error.code === pdfExternalXrefRequiredCode)) throw error;
        if (error instanceof Error && 'code' in error && error.code === 'PDF_SIGNED_EDITING_BLOCKED') {
          const certified = await engine.openPdf2CertifiedSession(name,bytes,{ ...engineOptions, documentId:source.pdfInstance ?? source.id }).catch(()=>undefined);
          if (certified) return certified;
          const { parsePdfDocumentModel } = await import('./engine/pdfRuntime/document/pdfDocumentModel.js');
          const model = loadProtectedPdfForReading(bytes, password) ?? parsePdfDocumentModel(Buffer.from(bytes));
          signedModels.set(source,model);
          if (model.security.encrypted) protectedModels.set(source,model);
          return;
        }
        const protectedPdf = loadProtectedPdfForReading(bytes, password);
        if (protectedPdf) protectedModels.set(source, protectedPdf);
      }
      return undefined;
    },
    async projection({ source, native }, request, signal) {
      if (request.view === 'ocr-languages') return ocr.languages(signal);
      // Bind the cleanup source before any asynchronous rendering preparation.
      const cleanup = request.view==='clean-copy' ? sessionAst(native?.ast?.()) : undefined;
      const pdf = await import('./engine/pdfRuntime/pdfEngine.js');
      const signedPdf = signedModels.get(source);
      const certification = native && 'certificationPolicy' in native && native.certificationPolicy
        ? record(native.certificationPolicy,'PDF 认证权限') : undefined;
      const legacyPageReorderOnly = native && 'legacyPageReorderOnly' in native && native.legacyPageReorderOnly === true;
      const ast = cleanup ?? sessionAst(native?.ast?.());
      const model = ast?.model;
      const protectedPdf = model?.security.encrypted ? model : protectedModels.get(source);
      const access = protectedPdf ? summarizePdfAccess(protectedPdf) : undefined;
      const policy=pdfActionPolicy(access,{writable:Boolean(ast),annotationsOnly:certification?.permission===3,formsOnly:certification?.permission===2,
        reorderOnly:Boolean(legacyPageReorderOnly),signed:Boolean(signedPdf)});
      if (typeof request.view==='string' && rewrittenCopies.has(request.view)) {
        const original=ast?.baseModel ?? signedPdf ?? protectedPdf;
        if (original && countPdfSignatures(original)) {
          throw Object.assign(new Error('重写副本会使原 PDF 的签名失效，已停止输出。原件保持不变。'),
            {code:'pdf-signature-rewrite',signatureImpact:'invalidated'});
        }
      }
      if (request.view === 'pdf-agent-ast' || request.view === 'selection-reference') {
        signal?.throwIfAborted();
        const reference = request.view === 'selection-reference';
        const selector = reference ? { scope: 'selection' } : record(request.selector, 'PDF 读取范围');
        const scope = selector.scope;
        if (!policy.actions.agentRead && !(scope==='capabilities' && access?.copy===false))
          throw new Error('当前 PDF 的用户权限不允许读取文档内容。');
        const { readPdfAgentAst,readPdfAgentSignatures } = await import('./engine/pdfRuntime/document/pdfAgentAst.js');
        if (native && !ast) throw new Error('当前 PDF AST 不可用，请重新打开');
        const snapshot = ast ?? await readOnlyTree(source);
        if (scope==='signatures')
          return readPdfAgentSignatures(snapshot,request.selector,omitUndefined({access,signal}));
        const hitContext=scope==='objects' && selector.point!==undefined
          ? (await drawing.context()).createCanvas(1,1).getContext('2d') : undefined;
        const options: Parameters<typeof readPdfAgentAst>[2] = {
          ...(hitContext !== undefined && { hitContext }),
          bindAttachment:resource=>attachmentResources.bind(snapshot,resource),
          filePath:source.name, ...engineOptions, ...(signal !== undefined && { signal }), ...(access !== undefined && { access }), readOnly:!native || request.readOnly === true
            || Boolean(certification) || legacyPageReorderOnly || access?.modify === false,
        };
        if (reference) {
          const { readPdfReferenceSelection } = await import('./engine/pdfRuntime/document/pdfReferenceSelection.js');
          const text = readPdfReferenceSelection(snapshot, request.anchor, options);
          return { text: request.materialize === true ? text : '' };
        }
        return readPdfAgentAst(snapshot, selector, options);
      }
      if (request.view==='ocr-drop-candidate') {
        if (!policy.actions.extract) throw new Error('当前 PDF 的用户权限不允许识别。');
        if (native && !ast) throw new Error('当前 PDF AST 不可用，请重新打开');
        const snapshot=ast ?? await readOnlyTree(source);
        signal?.throwIfAborted();
        return dropOcrCandidate(snapshot,request.page,request.candidateId,request.lineId);
      }
      if (request.view==='pdf-image-export') {
        const cancel=signal ?? new AbortController().signal;
        cancel.throwIfAborted();
        if (access?.copy===false) throw new Error('当前 PDF 的用户权限不允许导出图像。');
        if (native && !ast) throw new Error('当前 PDF AST 不可用，请重新打开');
        const { extractPdfImage }=await import('./image-extraction.js');
        return extractPdfImage(ast ?? await readOnlyTree(source),source.name,{
          filePath:source.name,...engineOptions,signal:cancel,...(access !== undefined && { access }),readOnly:!native || request.readOnly===true ||
            Boolean(certification) || legacyPageReorderOnly || access?.modify===false,
        },request,drawing,cancel);
      }
      if (request.view==='pdf-edit-plan') {
        const {Pdf2DocumentSession}=await import('./engine/pdfRuntime/editing/pdfDocumentSession.js');
        if (!ast || !(native instanceof Pdf2DocumentSession) || access?.copy===false)
          throw new Error('此 PDF 无法提供可编辑的 AST 预演');
        const cancel=signal ?? new AbortController().signal;
        cancel.throwIfAborted();
        const edit=record(request.edit,'PDF 编辑预演');
        if (typeof edit.operation!=='string' || Object.hasOwn(edit,'kind')) throw new Error('请选择 PDF Editor 操作');
        const restrictions=certification ? {certification,actions:policy.actions} : undefined;
        let staged: ReturnType<typeof native.stage>;
        try { staged=native.stage(edit) }
        catch(error) {
          if (!restrictions || !(error instanceof Error) || !('code' in error) || error.code!=='PDF_CERTIFICATION_DENIED') throw error;
          return {documentId:ast.documentId,baseRevision:ast.revision,changed:false,canCompile:false,
            ...restrictions,blockers:[{code:error.code,message:error.message}],output:{strategy:'blocked',objects:[]}};
        }
        const {ast:candidate,changes,affectedPages,pageRelations}=staged;
        const plan=planPdfCompilation(candidate);
        const warnings=[...candidate.diagnostics,...(plan.invalidatesLinearization
          ? [{code:'pdf-linearization',message:'保存会使原线性化提示失效'}] : [])];
        const textImpact=pdfTextImpact(ast,candidate,edit,engineOptions.environmentBonds,cancel);
        const prediction={...restrictions,...(textImpact?{textImpact}:{}),documentId:ast.documentId,baseRevision:ast.revision,candidateRevision:candidate.revision,
          changed:candidate!==ast,changes,affectedPages,...(pageRelations?{pageRelations}:{}),canCompile:plan.canCompile,blockers:plan.blockers,warnings,
          output:{strategy:plan.strategy,preservePrefix:plan.preservePrefix,objects:plan.objects.map(item=>item.key)}};
        const page=request.page;
        if (page===undefined) return structuredClone(prediction);
        if (typeof page!=='number' || !Number.isSafeInteger(page) || page<1 || page>candidate.pages.length)
          throw new RangeError('请选择预演范围内的 PDF 页面');
        const projected=pdf.createPdfPreviewDocumentSourceFromAst(source.name,candidate,engineOptions);
        const projection=await projected.createPreviewSnapshot(resourceUrl,{pageOffset:page-1,pageLimit:1},0);
        const rendered=await raster(projection,async id=>{
          const asset=await projected.readImageResourceBuffer(id);
          return {bytes:asset.buffer,mimeType:asset.mimeType};
        },cancel,1280,1.7,true);
        cancel.throwIfAborted();
        if (native.ast?.()!==ast) throw new Error('PDF 预演期间版本已变更');
        return {...structuredClone(prediction),page,width:rendered.width,height:rendered.height,
          image:rendered.canvas.toBuffer('image/png').toString('base64')};
      }
      if (request.view==='text'&&request.textFormat!==undefined) {
        if(access?.copy===false)throw new Error('当前 PDF 的用户权限不允许导出内容。');
        const frozen=ast??await readOnlyTree(source);
        const {exportPdfText}=await import('./engine/pdfRuntime/document/pdfTextExport.js');
        return exportPdfText(frozen,request.pageNumbers,request.textFormat,{filePath:source.name,...engineOptions,...(signal !== undefined && { signal })},request.textOrder,request.nativeTextOnly);
      }
      if (request.view==='pdf-output-tables') {
        if(access?.copy===false) throw new Error('当前 PDF 的用户权限不允许导出内容。');
        const frozen=ast ?? await readOnlyTree(source);
        const {readPdfSemanticAst}=await import('./engine/pdfRuntime/document/pdfSemanticAst.js');
        if(request.lastPage!==undefined && (typeof request.lastPage!=='number'||typeof request.page!=='number'
          ||request.lastPage<request.page||request.lastPage-request.page>=80))throw new RangeError('表格输出支持连续的 1 至 80 页。');
        const report=readPdfSemanticAst(frozen,{scope:'tables',page:request.page,lastPage:request.lastPage},
          {filePath:source.name,...engineOptions,readOnly:true,tableExport:true,...(signal !== undefined && { signal })});
        if (!('items' in report) || !report.complete) throw new Error('第 '+request.page+' 页表格未读完，请重新选择页面。');
        const warnings=(report.tableWarnings??[]).map(tableNotice);
        const conflict=warnings.find(issue=>issue.code!=='no-reliable-grid');
        if (conflict) {
          const place=conflict.rect ? '区域 ['+conflict.rect.join(', ')+']' : conflict.id;
          const message=conflict.code==='crosses-cell-boundary' ? '文字跨越单元格边界' : '表格结构不一致';
          throw new Error('第 '+conflict.page+' 页 '+place+' 存在冲突，'+message+'。请检查原表格或调整转换页码。');
        }
        return {documentId:frozen.documentId,revision:frozen.revision,warnings,cells:report.items.map(item=>{
          const {page,pageId,id,table,rowIndex,columnIndex,rowSpan,columnSpan,role,text,dataType,parts}=record(item);
          // Merged cells and inferred rows can span several source text runs.
          // Keep each run's UTF-16 range and AST anchor from this frozen tree.
          const {logicalTable,logicalRowIndex,repeatedHeader,continuedFrom}=record(item);
          return {page,pageId,id,table,rowIndex,columnIndex,rowSpan,columnSpan,role,text,dataType,parts,
            ...(request.lastPage!==undefined?{logicalTable,logicalRowIndex,repeatedHeader,continuedFrom}:{})};
        })};
      }
      if (request.view==='pdf-import-source') {
        if (protectedPdf || access?.copy===false || access?.assemble===false)
          throw new Error('来源 PDF 不允许提取或重组页面。');
        const frozen=ast ?? await readOnlyTree(source);
        signal?.throwIfAborted();
        const bytes=compilePdfDocumentAst(frozen,{mode:'full'});
        if(bytes.length>20*1024*1024)throw new Error('来源 PDF 快照超过 20 MiB。');
        return {documentId:frozen.documentId,revision:frozen.revision,dataBase64:bytes.toString('base64')};
      }
      if (request.view==='pdf-output-origin') {
        const frozen=ast ?? await readOnlyTree(source);
        // The office writer can outlive a typing transaction. All of its page,
        // text and asset requests must see the same persistent document tree.
        if (isOfficeReader(request.captureOffice) && ast && !protectedPdf && !signedPdf && !certification) {
          const reader=new NativeFormat('pdf',{...driver,open:async copy=>{
            readOnlyTrees.set(copy,frozen);
            return undefined;
          }});
          await reader.open({id:source.id,name:source.name,bytes:source.bytes,history:[],cursor:0,cleanCursor:0},signal);
          try { request.captureOffice(reader) }
          catch (error) {reader.close(source.id);throw error}
        }
        return {documentId:frozen.documentId,revision:frozen.revision,pageCount:frozen.pages.length};
      }
      if (request.view === 'security') return { encrypted: Boolean(protectedPdf), ...(access ? {access} : {}),
        ...(request.policy===true ? {policy,...(certification?{certification}:{})} : {}),
        ...(request.policy===true && protectedPdf && access
          ? {protection:pdfProtectionDetails(protectedPdf,access,policy,Boolean(signedPdf))} : {}),
        ...(protectedPdf && model ? {writable:true} : {}),
        ...(legacyPageReorderOnly ? {legacyPageReorderOnly:true} : {}),
        ...(protectedPdf?.security.publicKeyHandler ? { certificateEncrypted:true } : {}) };
      if (request.view === 'resource-cleanup-options' || request.view === 'resource-cleanup-copy') {
        if (!ast) throw new Error('请打开可编辑的 PDF 以清理未使用的资源。');
        const { inspectPdfResourceCleanup, createPdfResourceCleanupCopy } = await import('./engine/pdfRuntime/editing/pdfResourceCleanup.js');
        return request.view === 'resource-cleanup-options' ? inspectPdfResourceCleanup(ast, signal)
          : createPdfResourceCleanupCopy(ast, signal);
      }
      if (request.view === 'fast-web-options' || request.view === 'fast-web-copy') {
        if (!ast || !native || !fastWeb || protectedPdf || certification || signedPdf) throw new Error('请打开未加密的可编辑 PDF 以生成快速 Web 查看副本。');
        const cancel=signal ?? new AbortController().signal;
        if(request.view==='fast-web-options')return fastWeb.options(cancel);
        const copy=await fastWeb.copy(ast,cancel);
        if(native.ast?.()!==ast)throw new Error('PDF 已修改，请重新生成快速 Web 副本。');
        return copy;
      }
      if(request.view==='conformance-copy-options' || request.view==='conformance-copy') {
        if(!ast||!conformance||protectedPdf||certification) throw new Error('请打开未加密的可编辑 PDF 以保存归档副本。');
        const cancel=signal??new AbortController().signal;
        return request.view==='conformance-copy-options'?conformance.options(cancel):conformance.copy(ast,request.profile,cancel);
      }
      if (request.view === 'contents-plan') {
        signal?.throwIfAborted();
        const [{pdfGeneratedContents,planPdfContentsPages},{PdfDocumentModel}]=await Promise.all([
          import('./engine/pdfRuntime/editing/pdfContentsPages.js'),import('./engine/pdfRuntime/document/pdfDocumentModel.js'),
        ]);
        if(!(model instanceof PdfDocumentModel)) throw new Error('请在 PDF 编辑模式生成目录。');
        if(request.action==='inspect')return pdfGeneratedContents(model);
        const plan = planPdfContentsPages(model,request,page=>request.language==='en'?'Page '+page:'第 '+page+' 页',
          text=>editableOcrGlyphs(text,engineOptions.environmentBonds));
        return { ...plan, edit: pdfEditorIntent(plan.command) };
      }
      if (request.view === 'actions') {
        if (access && !access.copy) throw new Error('当前 PDF 的用户权限不允许复制或导出内容。');
        const [{ extractPdfActionRegistry },{ PdfDocumentModel }] = await Promise.all([
          import('./engine/pdfRuntime/document/pdfActionRegistry.js'),import('./engine/pdfRuntime/document/pdfDocumentModel.js'),
        ]);
        const documentModel = model instanceof PdfDocumentModel ? model : protectedPdf;
        if (!documentModel) throw new Error('PDF 操作声明不可用。');
        return extractPdfActionRegistry(documentModel,signal);
      }
      if (!policy.actions.print && request.print === true) throw new Error('当前 PDF 的用户权限不允许打印。');
      if (access && !access.copy && ['text','form-data','annotation-data','scan-export','compare-pdf','compare-pdf-page','page-image','ocr'].includes(String(request.view)))
        throw new Error('当前 PDF 的用户权限不允许复制或导出内容。');
      async function snapshot(window: Record<string, unknown>) {
        const prefix=assetPrefix(readingTree);
        const url = (filePath:string,resource:string)=>resourceUrl(filePath,prefix+resource);
        const result = bindPdfPreviewAttachments(await document.createPreviewSnapshot(url, window, 0),
          resource=>attachmentResources.bind(readingTree,resource));
        if (certification?.permission===2) return {...result, pdfCertifiedFill:certification,
          pdfAccess:{form:true,modify:false,annotate:false,assemble:false}};
        if (certification) return { ...result, pdfCertifiedAnnotationsOnly:true };
        if (!access) return signedPdf ? { ...result, pdfReadOnly:'signed' } : result;
        return { ...result, pdfAccess: access,
          ...(native && protectedPdf && !legacyPageReorderOnly ? {pdfWritableProtected:true} : {}),
          ...(legacyPageReorderOnly ? {pdfLegacyPageReorderOnly:true} : {}),
          ...(signedPdf ? {pdfReadOnly:'signed'} : {}),
          ...(!access.copy ? { pages: result.pages.map(page => ({ ...page, textItems: [] })) } : {}),
        };
      }
      if (request.view === 'signatures' || request.view === 'signed-revision') {
        signal?.throwIfAborted();
        const [{ inspectPdfSignatures,openPdfSignedRevision }, { PdfDocumentModel, parsePdfDocumentModel }] = await Promise.all([
          import('./engine/pdfRuntime/document/pdfSignatureInspection.js'),
          import('./engine/pdfRuntime/document/pdfDocumentModel.js'),
        ]);
        const documentModel = certification && native ? parsePdfDocumentModel(Buffer.from(native.serialize()))
          : model instanceof PdfDocumentModel ? model : (await readOnlyTree(source)).model;
        if (request.view === 'signatures') {
          const report = await inspectPdfSignatures(documentModel,{...(signal !== undefined && { signal })});
          return { ...report, encrypted:documentModel.security.encrypted };
        }
        const revision = await openPdfSignedRevision(documentModel,request.reference,request.signedRevision,signal);
        const reader = pdf.createPdfPreviewDocumentSourceFromModel(source.name,revision.model,engineOptions);
        const total = reader.document.pages.length;
        const page = request.page ?? 1;
        if (typeof page !== 'number' || !Number.isSafeInteger(page) || page < 1 || page > total)
          throw new RangeError('Select a page within the signed PDF revision.');
        const pagePreview = await reader.createPreviewSnapshot(resourceUrl,{pageOffset:page-1,pageLimit:1},0);
        const rendered = await raster(pagePreview,async id=>{
          const image = await reader.readImageResourceBuffer(id);
          return {mimeType:image.mimeType,bytes:image.buffer};
        },signal ?? new AbortController().signal,1400,1.5,true);
        return {revision:revision.revision,signedRevision:revision.revision,reference:request.reference,readOnly:true,
          end:revision.end,sha256:createHash('sha256').update(revision.model.originalBytes).digest('hex'),
          total,page,width:rendered.width,height:rendered.height,
          image:rendered.canvas.toBuffer('image/png').toString('base64')};
      }
      const compare = request.view === 'compare-pdf' || request.view === 'compare-pdf-page';
      const visibility = !compare && request.layerVisibility && typeof request.layerVisibility === 'object' && !isList(request.layerVisibility)
        ? Object.fromEntries(Object.entries(record(request.layerVisibility,'PDF 图层'))
            .filter((entry):entry is [string,boolean]=>typeof entry[1]==='boolean')) : undefined;
      const usage = !compare && request.print === true ? 'Print' : !compare && request.baseLayerConfig === true ? 'Default' : 'View';
      const declaredAppearance=request.annotationAppearance===undefined ? undefined : record(request.annotationAppearance,'PDF 批注外观');
      const annotationAppearance=declaredAppearance && typeof declaredAppearance.id==='string' && /^annot:\d+(?::\d+)?$/u.test(declaredAppearance.id)
        && (declaredAppearance.phase==='N' || declaredAppearance.phase==='R' || declaredAppearance.phase==='D') ? {id:declaredAppearance.id,phase:declaredAppearance.phase} : undefined;
      if (declaredAppearance && !annotationAppearance) throw new TypeError('请选择 PDF 批注及外观状态。');
      const printBox=request.printBox;
      if(printBox!==undefined && (request.print!==true ||
          (printBox!=='cropBox' && printBox!=='mediaBox' && printBox!=='bleedBox' && printBox!=='trimBox' && printBox!=='artBox')))
        throw new TypeError('请选择有效的 PDF 打印页面框。');
      const optionsForRead = { ...engineOptions, ...(printBox?{printBox} satisfies Pick<import('./engine/pdfRuntime/pdfTypes.js').ReadPdfOptions,'printBox'>:{}),
        documentId:source.pdfInstance ?? source.id, layers: { usage, ...(visibility !== undefined && { visibility }),
        ...(annotationAppearance ? {annotationAppearance} : {}),
        ...(!request.print && (!request.view || request.view === 'workbench') && request.hideReview === true
          ? {hideReview:true} : {}),
        ...((request.print === true || request.view==='scan-export') && request.printComments === false ? { comments: false } : {}),
        ...((request.print === true || request.view==='scan-export') && request.printForms === false ? { forms:false } : {}) } };
      if (native && !ast) throw new Error('当前 PDF AST 不可用，请重新打开');
      const readingTree=ast ?? await readOnlyTree(source);
      const readingModel=readingTree.model;
      if(request.view==='finalization-review'||request.view==='finalized-copy'){
        if(protectedPdf||legacyPageReorderOnly||access?.copy===false)
          throw new Error('受保护的 PDF 不可生成定稿副本。');
        const {pdfFinalizationInventory,preparePdfFinalization,verifyPdfFinalization}=
          await import('./engine/pdfRuntime/editing/pdfFinalization.js');
        signal?.throwIfAborted();
        if(request.view==='finalization-review'&&request.plan===undefined)
          return pdfFinalizationInventory(readingTree,signal);
        const plan=record(request.plan,'定稿设置');
        const {draft,report}=preparePdfFinalization(readingTree,plan,engineOptions.environmentBonds,signal);
        if(request.view==='finalization-review')return report;
        if(!isPublisher(request.publish)||request.confirmed!==true)
          throw new Error('请预检并确认要固化和保留的内容。');
        if(!report.before.signed&&(!native||!ast||certification||signedPdf||access?.modify===false))
          throw new Error('当前 PDF 不允许改写定稿副本。');
        const bytes=report.before.signed?Buffer.from(readingModel.originalBytes):compilePdfDocumentAst(draft,{mode:'full'});
        signal?.throwIfAborted();
        const digest=createHash('sha256').update(bytes).digest('hex');
        if(report.before.signed&&digest!==readingTree.source.digest)throw new Error('签名原文与当前文件不一致。');
        const {parsePdfDocumentAst}=await import('./engine/pdfRuntime/document/pdfDocumentAst.js');
        verifyPdfFinalization(report.after,parsePdfDocumentAst(bytes,{repairPageTree:false}),signal);
        signal?.throwIfAborted();
        if(ast&&native?.ast?.()!==ast)throw new Error('PDF 已修改，请重新预检。');
        request.publish(bytes);
        return {...report,digest};
      }
      if (request.view==='alternate-presentation-preview') {
        if (access?.copy===false) throw new Error('当前 PDF 的用户权限不允许导出嵌入媒体。');
        if (typeof request.presentationId!=='string' || !/^alternate-presentation:\d+$/u.test(request.presentationId)) {
          throw new TypeError('请选择有效的 PDF 幻灯片。');
        }
        signal?.throwIfAborted();
        const svg = readPdfAlternatePresentation(readingModel, request.presentationId);
        if (!svg) throw new Error('此 PDF 幻灯片没有支持的本地 SVG 首页。');
        return {svg};
      }
      if(request.view==='table-boundary-review'){
        if(!ast||!native||certification||legacyPageReorderOnly||access?.modify===false||access?.copy===false)
          throw new Error('当前 PDF 不允许复核表格编辑。');
        const {pdfTableBoundaryReview,planPdfTableColumns}=await import('./engine/pdfRuntime/document/pdfTableBoundaryReview.js');
        const review=pdfTableBoundaryReview(ast,request.page,{...engineOptions,...(signal !== undefined && { signal })});
        if(request.columnEdges!==undefined)return {edit:pdfEditorIntent(planPdfTableColumns(review,request))};
        const reader=pdf.createPdfPreviewDocumentSourceFromAst(source.name,ast,optionsForRead,true);
        const preview=await reader.createPreviewSnapshot(resourceUrl,{pageOffset:review.page-1,pageLimit:1},0);
        const {canvas,width,height}=await raster(preview,async id=>{
          const image=await reader.readImageResourceBuffer(id);
          return {mimeType:image.mimeType,bytes:image.buffer};
        },signal??new AbortController().signal,1280,2,true);
        signal?.throwIfAborted();
        if(native.ast?.()!==ast)throw new Error('PDF 已变化，请重新选择表格。');
        return {...review,width,height,image:canvas.toBuffer('image/png').toString('base64')};
      }
      if (request.view==='page-thumbnail') {
        if (access?.copy===false) throw new Error('当前 PDF 的用户权限不允许复制或导出内容。');
        if (typeof request.page!=='number' || !Number.isInteger(request.page) || request.page<1 || request.page>readingTree.pages.length) throw new RangeError('请选择有效的 PDF 页面。');
        signal?.throwIfAborted();
        if (request.source==='rendered') {
          const page=request.page;
          const reader=pdf.createPdfPreviewDocumentSourceFromAst(source.name,readingTree,optionsForRead,!!ast);
          const preview=await reader.createPreviewSnapshot(resourceUrl,{pageOffset:page-1,pageLimit:1},0);
          const {canvas}=await raster(preview,async id=>{
            const image=await reader.readImageResourceBuffer(id);
            return {mimeType:image.mimeType,bytes:image.buffer};
          },signal??new AbortController().signal,240,1,true);
          signal?.throwIfAborted();
          if (ast && native?.ast?.()!==ast) throw new Error('PDF 版本已变更，请重新获取缩略图。');
          return {page,source:'rendered',revision:readingTree.revision,pageId:itemAt(readingTree.pages, page-1).meta.nodeId,
            label:preview.pageLabels?.[page-1]?.label??String(page),width:canvas.width,height:canvas.height,
            image:canvas.toBuffer('image/png').toString('base64')};
        }
        const {readPdfAuthoredThumbnail}=await import('./engine/pdfRuntime/document/pdfCatalogResources.js');
        const documentModel=readingModel;
        const picture=readPdfAuthoredThumbnail(documentModel,request.page,engineOptions.environmentBonds);
        if (!picture) throw new Error('此 PDF 页面没有可读取的嵌入缩略图。');
        return {page:request.page,width:picture.width,height:picture.height,image:picture.bytes.toString('base64')};
      }
      if (request.view==='embedded-link') {
        const {resolvePdfEmbeddedNavigation}=await import('./engine/pdfRuntime/document/pdfEmbeddedNavigation.js');
        if (access?.copy===false) throw new Error('当前 PDF 的用户权限不允许复制或导出内容。');
        const readable=readingModel;
        const selected=typeof request.annotationId==='string' && typeof request.page==='number'
          ? resolvePdfEmbeddedNavigation(readable,request.page,request.annotationId) : undefined;
        if (!selected) throw new Error('找不到此链接指向的内嵌 PDF 页面。');
        const reader=pdf.createPdfPreviewDocumentSourceFromModel(selected.name,selected.model,engineOptions);
        const preview=await reader.createPreviewSnapshot(resourceUrl,{pageOffset:selected.page-1,pageLimit:1},0);
        const rendered=await raster(preview,async id=>{
          const image=await reader.readImageResourceBuffer(id);
          return {bytes:image.buffer,mimeType:image.mimeType};
        },signal ?? new AbortController().signal,1400,2,true);
        return {name:selected.name,page:selected.page,total:selected.total,image:rendered.canvas.toBuffer('image/png').toString('base64')};
      }
      if (request.view==='model-preview') {
        const [{readPdfInitialModelSource},{renderPdfInitialModelView}]=await Promise.all([
          import('./engine/pdfRuntime/document/pdfSpecialAnnotationStructure.js'),
          import('./engine/pdfRuntime/model3d/pdfModelPreview.js'),
        ]);
        const readable=readingModel;
        const selected=typeof request.annotationId==='string' && typeof request.assetRef==='string'
          ? readPdfInitialModelSource(readable,request.annotationId,request.assetRef) : undefined;
        if(!selected) throw new Error('此批注没有可预览的内嵌三维模型。');
        const elapsed=request.modelElapsed??0;
        if(typeof elapsed!=='number') throw new TypeError('Invalid PDF model animation time');
        const activeSignal=signal ?? new AbortController().signal;
        return renderPdfInitialModelView(selected,drawing,activeSignal,elapsed,async (ref,width,height,scale)=>{
          const [{pdfModelOverlayDocument},pdf]=await Promise.all([
            import('./engine/pdfRuntime/model3d/pdfModelOverlay.js'),import('./engine/pdfRuntime/pdfEngine.js'),
          ]);
          const overlay=pdf.createPdfPreviewDocumentSourceFromAst(source.name,
            pdfModelOverlayDocument(readingTree,ref,width,height,scale),engineOptions);
          const preview=await overlay.createPreviewSnapshot(resourceUrl,{pageLimit:1},0);
          const rendered=await raster(preview,async id=>{
            const image=await overlay.readImageResourceBuffer(id);
            return {bytes:image.buffer,mimeType:image.mimeType};
          },activeSignal,Math.max(width,height),1);
          return rendered.canvas;
        });
      }
      if (request.view==='rich-media-view') {
        if (access?.copy===false) throw new Error('当前 PDF 的用户权限不允许复制或导出内容。');
        const [{readPdfRichMediaViewSnapshot},{encodePdfImageStreamAsPng},{createPdfImageEncodingContext}]=await Promise.all([
          import('./engine/pdfRuntime/document/pdfRichMediaLegacy.js'),import('./engine/pdfRuntime/image/pdfImageEncoding.js'),
          import('./engine/pdfRuntime/content/pdfStreamContexts.js'),
        ]);
        const readable=readingModel;
        const selected=typeof request.annotationId==='string' && typeof request.page==='number' && typeof request.viewRef==='string'
          ? readPdfRichMediaViewSnapshot(readable,request.page,request.annotationId,request.viewRef) : undefined;
        if (!selected) throw new Error('此富媒体视图没有可预览的快照。');
        signal?.throwIfAborted();
        const imageContext=createPdfImageEncodingContext(readable.objects,engineOptions.environmentBonds,selected.resources);
        const encoded=encodePdfImageStreamAsPng(imageContext,selected.image);
        return {name:selected.name,width:selected.width,height:selected.height,image:encoded.toString('base64')};
      }
      if (request.view==='annotation-appearances') {
        const {inspectPdfAnnotationAppearances}=await import('./engine/pdfRuntime/document/pdfAnnotationAppearanceRegistry.js');
        const inspected=readingModel;
        return inspectPdfAnnotationAppearances(inspected,signal);
      }
      if (request.view==='output-proof-options') {
        return {available:access?.print!==false,engine:'mokrew',profile:'CMYK'};
      }
      if (request.view === 'process-screen-proof') {
        if (access?.print === false) throw new Error('当前 PDF 的权限不允许预览打印色版。');
        const [{ processColorant, renderPdfProcessPlate }, { createCanvas }] = await Promise.all([
          import('./engine/pdfRuntime/graphics/pdfProcessScreenProof.js'),
          drawing.context(),
        ]);
        const page = Number(request.page);
        const channel = processColorant(request.colorant);
        const proofModel = readingModel;
        const plate = renderPdfProcessPlate(proofModel, page, channel, signal);
        const canvas = createCanvas(plate.width, plate.height);
        const context = canvas.getContext('2d');
        const image = context.createImageData(plate.width, plate.height);
        image.data.set(plate.pixels);
        context.putImageData(image, 0, 0);
        return { page, colorant: channel, width: plate.width, height: plate.height, dpi: plate.dpi,
          screens: plate.screens, image: canvas.toBuffer('image/png').toString('base64') };
      }
      if (request.view === 'output-proof') {
        if (access?.print === false) throw new Error('PDF printing permission is required for an output proof');
        const proofAst=ast ?? await readOnlyTree(source);
        const proofModel=proofAst.model;
        const page=Number(request.page);
        const total=proofModel.getPages().length;
        if (!Number.isSafeInteger(page) || page<1 || page>total) throw new RangeError('Select a page within the PDF');
        const { profile, proofSpace } = selectPdfProofProfile(proofModel,page,typeof request.outputIntent==='string' ? request.outputIntent : '',engineOptions.environmentBonds);
        if (request.overprint===true) {
          if(proofSpace.components!==4)throw new Error('叠印预览需要 CMYK 输出配置。');
          const cancel=signal??new AbortController().signal;
          cancel.throwIfAborted();
          const ink=pdfOverprintProof();
          const proof=pdf.createPdfPreviewDocumentSourceFromAst(source.name,proofAst,{
            ...optionsForRead,layers:{...optionsForRead.layers,usage:'Print'},
            environmentBonds:{...engineOptions.environmentBonds,pdfInkProof:ink.brush},
          },Boolean(ast));
          const snapshot=await proof.createPreviewSnapshot(resourceUrl,{pageOffset:page-1,pageLimit:1},0);
          const paper=snapshot.pages[0];
          if(!paper || !isList(paper.renderOps)||'unreadableContent' in paper && paper.unreadableContent)
            throw new Error('该页绘制指令不完整，无法模拟叠印。');
          const colorant=request.colorant;
          if(colorant!==undefined && (typeof colorant!=='string'||!ink.names.includes(colorant)))throw new Error('请重新选择色版。');
          const planes:Uint8Array[]=[];
          let result:Awaited<ReturnType<typeof raster>>|undefined;
          for(const name of ink.names) {
            if(colorant!==undefined && colorant!==name)continue;
            cancel.throwIfAborted();
            const renderOps=plateCommands(paper.renderOps,name);
            result=await raster({...snapshot,pages:[{...paper,renderOps}]},async()=>undefined,cancel,1400,2,true);
            const {canvas}=result;
            if(colorant===undefined){
              const pixels=canvas.getContext('2d').getImageData(0,0,canvas.width,canvas.height).data;
              const plane=new Uint8Array(canvas.width*canvas.height);
              for(let i=0;i<plane.length;i++)plane[i]=255-itemAt(pixels, i*4);
              planes.push(plane);
            }
          }
          if(!result)throw new Error('输出色版不可用。');
          const {canvas,width,height}=result;
          if(colorant===undefined){
            const context=canvas.getContext('2d');
            const output=context.createImageData(canvas.width,canvas.height);
            ink.compose(planes,output.data,proofSpace.transform,cancel);
            context.putImageData(output,0,0);
          }
          return {page,total,profile,width,height,overprint:true,engine:'mokrew',colorants:ink.names,colorant,
            image:canvas.toBuffer('image/png').toString('base64')};
        }
        const proofOptions = {
          ...optionsForRead, layers:{ ...optionsForRead.layers, usage:'Print' },
          environmentBonds:{ ...engineOptions.environmentBonds, pdfProofSpace:proofSpace },
        };
        const proof=pdf.createPdfPreviewDocumentSourceFromAst(source.name,proofAst,proofOptions,Boolean(ast));
        const preview=await proof.createPreviewSnapshot(resourceUrl,{pageOffset:page-1,pageLimit:1},0);
        const rendered=await raster(preview,async id=>{
          const image=await proof.readImageResourceBuffer(id);
          return {bytes:image.buffer,mimeType:image.mimeType};
        },signal ?? new AbortController().signal,1400,2,true);
        return {page,total,profile,width:rendered.width,height:rendered.height,
          image:rendered.canvas.toBuffer('image/png').toString('base64')};
      }
      if (request.view === 'profile-inspection') {
        if (!readingModel) throw new Error('Open a readable PDF to inspect its profile');
        return inspectSelectedPdfProfile(readingModel, typeof request.profile==='string' ? request.profile : '', signal);
      }
      const document = pdf.createPdfPreviewDocumentSourceFromAst(source.name,readingTree,optionsForRead,!!ast);
      if (request.view==='pdf-display-tile') {
        if(!policy.actions.agentRead || access?.copy===false)throw new Error('当前 PDF 的用户权限不允许导出图块。');
        const desired=displayRequest(request,readingTree.pages.length);
        const {page,scale,tile}=desired;
        const profile=displayProfiles.resolve(desired.target);
        const cancel=signal??new AbortController().signal;
        const key=JSON.stringify([desired,optionsForRead.layers]);
        const verify=()=>{
          cancel.throwIfAborted();
          if(native && native.ast?.()!==readingTree)throw new Error('文档修订已变化，请重新读取页面。');
        };
        const result=await displayCache.read(source,readingTree,key,async()=>{
          const preview=await document.createPreviewSnapshot(resourceUrl,{pageOffset:page-1,pageLimit:1},0);
          const paper=preview.pages[0];
          if (!paper) throw new Error('PDF 页面不存在。');
          const {resolvePdfCanvasBitmapSize,pdfTileReplayBounds}=await import('@mokrew/document/canvas/pdfCanvasDevice');
          const bitmap=resolvePdfCanvasBitmapSize(paper,scale);
          const geometry=displayGeometry({...paper},bitmap,tile,scale,profile);
          const bounds=pdfTileReplayBounds(isList(paper.renderOps)?paper.renderOps:[],bitmap,tile);
          if(bounds.width===bitmap.width && bounds.height===bitmap.height)geometry.composition='page';
          const rendered=await raster(preview,async id=>{
            const image=await document.readImageResourceBuffer(id);
            return {bytes:image.buffer,mimeType:image.mimeType};
          },cancel,Infinity,scale,profile?.output!=='transparent-paper',geometry.composition==='tile'?tile:undefined);
          let canvas=rendered.canvas;
          if(geometry.composition==='page' && (canvas.width!==tile.width||canvas.height!==tile.height)){
            canvas=rendered.createCanvas(tile.width,tile.height);
            canvas.getContext('2d').drawImage(rendered.canvas,-tile.x,-tile.y);
          }
          return {...geometry,bytes:Uint8Array.from(canvas.toBuffer('image/png'))};
        },verify,page);
        verify();
        return {...desired,...result,mimeType:'image/png',documentId:readingTree.documentId,revision:readingTree.revision};
      }
      if (request.view==='pdf-accessible-page') {
        if (!policy.actions.assistive) throw new Error('当前 PDF 的用户权限不允许辅助阅读。');
        const page=request.page;
        if (typeof page!=='number'||!Number.isSafeInteger(page)||page<1||page>readingTree.pages.length)
          throw new RangeError('PDF 辅助阅读页码无效');
        signal?.throwIfAborted();
        const {assistivePage}=await import('./assistive-reading.js');
        const accessible=await document.createPreviewSnapshot(resourceUrl,{pageOffset:page-1,pageLimit:1},0);
        signal?.throwIfAborted();
        if (ast && native?.ast?.()!==ast) throw new Error('PDF 版本已变更，请重新阅读');
        return assistivePage(accessible);
      }
      if (request.view==='pdf-output-input') {
        if (access?.copy===false) throw new Error('当前 PDF 的用户权限不允许导出内容。');
        const page=request.page;
        if (page===undefined) return snapshot({pageLimit:0});
        if (typeof page!=='number'||!Number.isSafeInteger(page)||page<1||page>document.document.pages.length) {
          throw new RangeError('PDF 输出页码无效');
        }
        const result=request.slideObjects===true
          ?await document.createPreviewSnapshot(resourceUrl,{pageOffset:page-1,pageLimit:1,slideObjects:true},0)
          :await snapshot({pageOffset:page-1,pageLimit:1});
        const outputPage=result.pages[0];
        if (!outputPage || 'unreadableContent' in outputPage && outputPage.unreadableContent) throw new Error('无法完整读取所选 PDF 页面。');
        if(request.slideObjects===true){
          const {slideObjects}=await import('./slide-objects.js');
          const cancel=signal??new AbortController().signal;
          const paper=outputPage;
          const projected=await slideObjects(paper,cancel,async renderOps=>{
            const {canvas,createCanvas,width,height}=await raster({...result,pages:[{...paper,renderOps}]},async id=>{
              const image=await document.readImageResourceBuffer(id);
              return image?{bytes:image.buffer,mimeType:image.mimeType}:undefined;
            },cancel,1800,2);
            const w=canvas.width,h=canvas.height;
            const pixels=canvas.getContext('2d').getImageData(0,0,w,h).data;
            let left=w,right=0,top=h,bottom=0;
            for(let y=0;y<h;y++)for(let x=0;x<w;x++)if(pixels[(y*w+x)*4+3]){
              left=Math.min(x,left);right=Math.max(x+1,right);
              top=Math.min(y,top);bottom=Math.max(y+1,bottom);
            }
            if(left===w)return;
            const crop=createCanvas(right-left,bottom-top);
            crop.getContext('2d').drawImage(canvas,-left,-top);
            return {base64:crop.toBuffer('image/png').toString('base64'),
              bounds:{x:left*width/w,y:top*height/h,width:(right-left)*width/w,height:(bottom-top)*height/h}};
          });
          return {width:paper.width,height:paper.height,...projected};
        }
        return result;
      }
      if (request.view==='page-source-copy') {
        const {projectPdfPageSource}=await import('./page-source.js');
        return projectPdfPageSource(request.input,drawing,engineOptions.environmentBonds,signal??new AbortController().signal);
      }
      if (request.view==='page-import-preview') {
        if (!ast || protectedPdf || access?.assemble===false) throw new Error('请打开可编辑的未加密 PDF 以预览插页。');
        if (!isList(request.sources) || !request.sources.length) throw new Error('请选择来源 PDF。');
        const [{readPdfPageImportSource,pdfReplacementImpact},{previewPdfDocumentAstCommand},{prepareImportedAcroForm},{extractPdfDocumentStructure}]=await Promise.all([
          import('./engine/pdfRuntime/editing/pdfPageImport.js'),import('./engine/pdfRuntime/editing/pdfDocumentSession.js'),
          import('./engine/pdfRuntime/editing/pdfPageImportForm.js'),import('./engine/pdfRuntime/document/pdfDocumentStructure.js'),
        ]);
        const cancel=signal ?? new AbortController().signal;
        let candidate=ast;
        const summaries: { file:string; links:number; bookmarks:number; tagged:boolean; renamed:[string,string][]; replacement?:ReturnType<typeof pdfReplacementImpact>['impact'] }[]=[];
        const positions:{source:number;label:string;destination:number;file:string}[]=[];
        for (const entry of request.sources) {
          cancel.throwIfAborted();
          const item=record(entry,'PDF 来源'), edit=record(item.edit,'PDF 插页操作');
          if (typeof item.name!=='string' || !['importPages','insertBlankPage'].includes(String(edit.operation))) {
            throw new TypeError('请选择有效的 PDF 插页操作。');
          }
          if (edit.operation==='insertBlankPage') {
            candidate=previewPdfDocumentAstCommand(candidate,edit);
            positions.push({source:0,label:'',destination:Number(edit.position),file:item.name});
            continue;
          }
          const imported=readPdfPageImportSource(edit.dataBase64).model;
          const structure=extractPdfDocumentStructure(imported);
          const count=imported.getPages().length;
          const numbers=isList(edit.pageNumbers) ? edit.pageNumbers : Array.from({length:count},(_,index)=>index+1);
          if(!numbers.every(finite)) throw new TypeError("请选择有效的 PDF 页码。");
          const at=Number(edit.replacePage ?? edit.position ?? candidate.model.getPages().length+1);
          const replacement=edit.replacePage===undefined?undefined:pdfReplacementImpact(candidate.model,at,edit.replacementPolicy).impact;
          const renamed=edit.replacePage===undefined && (numbers.length===count ||
            structure.formFields.some(f=>f.widgets?.some(w=>w.pageNumber!==undefined && numbers.includes(w.pageNumber))))
            ? prepareImportedAcroForm(candidate.model,imported)?.renamedNames ?? [] : [];
          candidate=previewPdfDocumentAstCommand(candidate,edit);
          const labels=new Map<number,string>((structure.pageLabels??[]).map((label:{pageNumber:number;label:string})=>[label.pageNumber,label.label]));
          const links=numbers.reduce((sum,page)=>sum+(structure.pageAnnotations.get(page) ?? []).filter((item:{subtype?:string;destination?:unknown})=>
            item.subtype==='Link' && item.destination).length,0);
          for (const [index,page] of numbers.entries()) positions.push({source:page,label:labels.get(page) ?? String(page),destination:at+index,file:item.name});
          summaries.push({file:item.name,links,bookmarks:structure.outline.length,tagged:Boolean(structure.logicalStructure?.elements?.length),renamed,...(replacement !== undefined && { replacement })});
        }
        const staged=pdf.createPdfPreviewDocumentSourceFromAst(source.name,candidate,engineOptions);
        const {pageSizes}=await staged.createPreviewSnapshot(resourceUrl,{pageLimit:0},0);
        const offset=Number.isSafeInteger(request.offset) && Number(request.offset)>=0 ? Number(request.offset) : 0;
        const pages=positions.map(row=>({...row,...pageSizes[row.destination-1]}));
        const thumbnails=await Promise.all(pages.slice(offset,offset+8).map(async ({destination})=>{
          cancel.throwIfAborted();
          const preview=await staged.createPreviewSnapshot(resourceUrl,{pageOffset:destination-1,pageLimit:1},0);
          const {canvas}=await raster(preview,async id=>{
            const asset=await staged.readImageResourceBuffer(id);
            return {bytes:asset.buffer,mimeType:asset.mimeType};
          },cancel,116,1,true);
          return {destination,image:canvas.toBuffer('image/png').toString('base64')};
        }));
        return {pages,summaries,thumbnails,more:offset+thumbnails.length<pages.length};
      }
      if(request.view==='compressed-copy'){
        if(!ast||!native||signedPdf||certification||protectedPdf||legacyPageReorderOnly||access?.modify===false||
          access?.copy===false||!isPublisher(request.publish))throw new Error('仅可压缩允许修改和复制、无签名且未加密的 PDF。');
        const {compressedPdfCopy}=await import('./compressed-copy.js');
        const cancel=signal??new AbortController().signal;
        const {bytes,compression}=await compressedPdfCopy(ast,request.quality,drawing,cancel);
        if(native.ast?.()!==ast)throw new Error('PDF 已修改，请重新检查压缩选项。');
        if(request.inspect!==true)request.publish(bytes);
        return {compression};
      }
      if(request.view==='watermark-copy'){
        if(!ast||!native||signedPdf||certification||protectedPdf||legacyPageReorderOnly||access?.modify===false||
          access?.copy===false||!isPublisher(request.publish))throw new Error('受限或已签名的 PDF 不允许批量更改水印。');
        const {pdfWatermarkCopyPlan}=await import('./engine/pdfRuntime/editing/pdfPageDecorations.js');
        const {previewPdfDocumentAstCommand}=await import('./engine/pdfRuntime/editing/pdfDocumentSession.js');
        signal?.throwIfAborted();
        if(native.ast?.()!==ast)throw new Error('PDF 已变化，请重新选择水印。');
        const {written,skipped,edits}=pdfWatermarkCopyPlan(ast.model,request.pages,record(request.watermark,'水印设置'),
          engineOptions.environmentBonds,signal);
        if(request.inspect===true)return {written,skipped};
        if(!written.length)throw new Error('所选页面没有匹配的独立水印，未写出副本。');
        const draft=previewPdfDocumentAstCommand(ast,{operation:'batch',edits},engineOptions.environmentBonds);
        signal?.throwIfAborted();
        const bytes=compilePdfDocumentAst(draft,{mode:'full'});
        signal?.throwIfAborted();
        request.publish(bytes);
        return {written,skipped};
      }
      if (request.view === 'ocr-layer-copy') {
        if (!ast || !native || signedPdf || certification || protectedPdf || legacyPageReorderOnly ||
            access?.modify===false || access?.copy===false || !isPublisher(request.publish)) {
          throw new Error('仅可为未加密、无签名、允许编辑的 PDF 生成可搜索副本。');
        }
        if(!batchProposals(request.proposals) || !strings(request.languages))throw new Error('请先识别所选页。');
        const pages=batchOcrPages(ast,request.proposals,request.languages);
        if(!pages.length)throw new Error('所选页面没有需要添加的识别文字，未写出副本。');
        const {previewPdfDocumentAstCommand}=await import('./engine/pdfRuntime/editing/pdfDocumentSession.js');
        signal?.throwIfAborted();
        if(native.ast?.()!==ast)throw new Error('PDF 已修改，请重新识别。');
        const draft=previewPdfDocumentAstCommand(ast,{operation:'writeOcrTextLayer',pages},engineOptions.environmentBonds);
        const bytes=compilePdfDocumentAst(draft,{mode:'full'});
        signal?.throwIfAborted();
        request.publish(bytes);
        return {written:pages.map(item=>item.pageNumber)};
      }
      if (request.view === 'page-copy') {
        if (access?.assemble === false || access?.copy === false) throw new Error('当前 PDF 权限不允许抽取页面。');
        if (!ast || protectedPdf) throw new Error('Open an unsigned and unencrypted PDF to extract its native pages');
        const { selectPdfCopyPages } = await import('./engine/pdfRuntime/editing/pdfPageCopy.js');
        signal?.throwIfAborted();
        const selected = selectPdfCopyPages(ast, request.pageNumbers, request.omitUnselectedBookmarks===true);
        const bytes = compilePdfDocumentAst(selected, { mode:'full', preservePageTree:false });
        signal?.throwIfAborted();
        return { pages: selected.pages.length, base64: bytes.toString('base64') };
      }
      if (compare) {
        const cancel = signal ?? new AbortController().signal;
        const capture = async (requested: unknown): Promise<CapturedPdfPage> => {
          const page = requested === undefined ? 1 : requested;
          if (typeof page !== 'number' || !Number.isSafeInteger(page) || page < 0) throw new RangeError('Invalid comparison page');
          const total = document.document.pages.length;
          if (page === 0 || page > total) return { name: source.name, total, page: 0, width: 0, height: 0, tokens: [] };
          const { preview, runs } = document.comparisonSnapshot(page, resourceUrl);
          const rendered = await raster(preview, async id => {
            const image = await document.readImageResourceBuffer(id);
            return { mimeType: image.mimeType, bytes: image.buffer };
          }, cancel, 1200, 1.5, true);
          return {
            name: source.name, total, page, width: rendered.width, height: rendered.height,
            image: rendered.canvas.toBuffer('image/png').toString('base64'),
            tokens: tokenizePdfComparison(runs, rendered.width, rendered.height),
          };
        };
        const {pdfComparisonPlan,alignPdfPages,comparePdfNodes,comparisonPlan}=await import('./compare-ast.js');
        const plan=()=>pdfComparisonPlan(readingTree,{...optionsForRead,filePath:source.name,...(access !== undefined && { access }),readOnly:true},cancel);
        if (request.view === 'compare-pdf-page') return request.plan===true ? plan() : capture(request.page);
        if (!isReference(request.reference)) throw new Error('Choose a second PDF to compare');
        const reference=request.reference;
        if(request.align===true) {
          const [a,b]=await Promise.all([plan(),Promise.resolve(reference(0,true)).then(comparisonPlan)]);
          const pairs=alignPdfPages(a,b);
          let index=request.pairIndex;
          if(index===undefined)index=Math.max(0,pairs.findIndex(p=>p.left?.page===request.leftPage));
          if(typeof index!=='number'||!Number.isSafeInteger(index)||index<0||index>=pairs.length)
            throw new RangeError('比对页组不存在');
          const selected=itemAt(pairs, index);
          const [left,right]=await Promise.all([capture(selected.left?.page??0),
            Promise.resolve(reference(selected.right?.page??0,false)).then(capturedPage)]);
          const diff=await comparePdfPages(await drawing.context(),left,right,cancel);
          const pair=comparePdfNodes(selected,diff.changedPixels);
          return {...diff,alignment:{index,pair,sources:[a.source,b.source],
            pairs:pairs.map((p,k)=>k===index?pair:comparePdfNodes(p))}};
        }
        const [left, right] = await Promise.all([capture(request.leftPage), Promise.resolve(reference()).then(capturedPage)]);
        if (!left.page && !right.page) throw new Error('Choose at least one existing PDF page');
        return comparePdfPages(await drawing.context(), left, right, cancel);
      }
      if (request.view === 'clean-copy-options' || request.view === 'clean-copy') {
        const original = ast ?? signedPdf;
        if (!original) throw new Error('Open an unencrypted PDF to inspect cleanup');
        if (request.view === 'clean-copy-options') return pdfCleanCopyOptions(original);
        signal?.throwIfAborted();
        const { bytes, ...report } = createPdfCleanCopy(original, request);
        const origin=ast && {documentId:ast.documentId,revision:ast.revision,pageCount:ast.pages.length};
        return { ...report, origin, digest:createHash('sha256').update(bytes).digest('hex'),
          size: bytes.length, base64: bytes.toString('base64') };
      }
      if (request.view==='form-data-import-preview') {
        if (!ast || certification || access?.form===false) throw new Error('当前 PDF 不允许导入表单数据。');
        signal?.throwIfAborted();
        const {dataBase64,fieldNames}=request;
        if (typeof dataBase64 !== 'string') throw new TypeError('A supported FDF or XFDF form-data file is required');
        if (fieldNames !== undefined && (!isList(fieldNames) || !fieldNames.every(name => typeof name === 'string')))
          throw new Error('待导入字段为空、重复或已从交换文件中移除。');
        return previewPdfFormImport(ast.model,{dataBase64,...(fieldNames !== undefined && { fieldNames })});
      }
      if (request.view==='form-fields-copy' || request.view==='annotation-flatten-copy') {
        const annotations=request.view==='annotation-flatten-copy';
        if (!ast || certification || protectedPdf || access?.copy===false ||
            (annotations ? access?.annotate===false : access?.form===false)) throw new Error('当前 PDF 不允许生成扁平化副本。');
        const selected=annotations ? request.annotationIds : request.fieldIds;
        if (!isList(selected) || !selected.length || selected.length>1000 || !selected.every(item=>typeof item==='string')) {
          throw new TypeError('请选择要在副本中扁平化的对象。');
        }
        signal?.throwIfAborted();
        const [{previewPdfDocumentAstCommand},{compilePdfDocumentAst}]=await Promise.all([
          import('./engine/pdfRuntime/editing/pdfDocumentSession.js'),import('./engine/pdfRuntime/document/pdfDocumentAst.js'),
        ]);
        const draft=previewPdfDocumentAstCommand(ast,annotations
          ? {operation:'flattenAnnotations',pageNumber:request.pageNumber,annotationIds:selected,includeLinkBorder:request.includeLinkBorder===true}
          : {operation:'flattenFields',fieldIds:selected});
        const bytes=compilePdfDocumentAst(draft,{mode:'full'});
        signal?.throwIfAborted();
        return {base64:bytes.toString('base64')};
      }
      // Compare the planned, already sanitized model to a fresh parse of the downloaded file.
      // Only digests and page coordinates leave this process. Object references change on full rewrite.
      type SelectionRanges=Parameters<typeof verifyRedactedPage>[2];
      function validRange(value:unknown):value is SelectionRanges[number] {
        if (!value || typeof value!=='object' || !('page' in value) || !Number.isSafeInteger(value.page)
          || !('polygons' in value) || !isList(value.polygons) || !value.polygons.length) return false;
        return value.polygons.every((polygon:unknown)=>isList(polygon) && polygon.length===4 &&
          polygon.every((point:unknown)=>isList(point) && point.length===2 && point.every(Number.isFinite)));
      }
      async function redactionChecks(model:PdfDocumentModel,ranges:SelectionRanges) {
        const reader=pdf.createPdfPreviewDocumentSourceFromModel('redaction.pdf',model,engineOptions);
        const digest=(data:unknown)=>createHash('sha256').update(JSON.stringify(data,(_,value:unknown)=>
          typeof value==='number' ? Math.round(value*1e5)/1e5 : value)).digest('hex');
        const imageStreams=digest(inspectRedactedImageStreams(model,signal));
        const checks: { page: number; regions: SelectionRanges; remaining: number; rendered: string; glyphs: string; copy: string; search: string; images: string; paths: string; }[]=[];
        for (const page of new Set(ranges.map(item=>item.page))) {
          signal?.throwIfAborted();
          const regions=ranges.filter(item=>item.page===page);
          const {remaining,glyphs}=verifyRedactedPage(model,page,regions,engineOptions.environmentBonds);
          const preview=await reader.createPreviewSnapshot(resourceUrl,{pageOffset:page-1,pageLimit:1,textHitGeometry:true},0);
          const assets:string[]=[];
          const {canvas}=await raster(preview,async id=>{
            const asset=await reader.readImageResourceBuffer(id);
            assets.push(createHash('sha256').update(asset.buffer).digest('hex'));
            return {mimeType:asset.mimeType,bytes:asset.buffer};
          },signal ?? new AbortController().signal,3200,3,true);
          const rendered=createHash('sha256').update(canvas.getContext('2d').getImageData(0,0,canvas.width,canvas.height).data).digest('hex');
          const entry=itemAt(preview.pages, 0);
          const copy=entry.textItems.map(item=>[item.text,item.source,item.x,item.y,item.width,item.height]);
          const paths=entry.renderOps.filter((op:Record<string,unknown>)=>
            /path|moveTo|lineTo|curveTo|fill|stroke|clip|rect/iu.test(String(op.type)))
            .map((op:Record<string,unknown>)=>[op.type,op.x,op.y,op.args,op.path,op.points,op.width,op.height]);
          checks.push({page,regions,remaining,rendered,glyphs:digest(glyphs),copy:digest(copy),
            search:digest(reader.readTextPages(undefined,[page])),images:digest([imageStreams,assets.sort()]),paths:digest(paths)});
        }
        return checks;
      }
      function failedRedactionChecks(actual:Awaited<ReturnType<typeof redactionChecks>>,expected:Record<string,unknown>[]) {
        return actual.filter((check,i)=>check.remaining || check.page!==expected[i]?.page
          || (['rendered','glyphs','copy','search','images','paths'] as const).some(key=>check[key]!==expected[i]?.[key]));
      }
      if (request.view==='redacted-copy-verification') {
        const digest=request.digest;
        if (typeof digest!=='string' || !/^[0-9a-f]{64}$/u.test(digest)) throw new TypeError('Expected the fingerprint of a generated redacted PDF');
        signal?.throwIfAborted();
        const matches=createHash('sha256').update(source.bytes).digest('hex')===digest;
        if (!matches) return {matches:false};
        const {parsePdfDocumentAst}=await import('./engine/pdfRuntime/document/pdfDocumentAst.js');
        const parsed=parsePdfDocumentAst(source.bytes,{repairPageTree:false}).model;
        const pending=pdfTextRedactionOptions(parsed).marks;
        const result={matches:true,revisions:parsed.xref.revisions.length,pages:parsed.getPages().length,pendingMarks:pending.length};
        const expected=request.checks;
        if (!isList(expected) || !expected.every(isObject) || !expected.length || expected.length>250) return {...result,contentMatches:false};
        const ranges=expected.flatMap(entry=>record(entry,'PDF 脱敏核验').regions);
        if (ranges.length>250 || !ranges.every(validRange)) {
          throw new Error('请选择有效的脱敏核验范围。');
        }
        const actual=await redactionChecks(parsed,ranges);
        signal?.throwIfAborted();
        const failed=failedRedactionChecks(actual,expected);
        return {...result,contentMatches:actual.length===expected.length && !failed.length,failedPages:failed.map(check=>check.page)};
      }
      if (request.view === 'text-redaction-options' || request.view === 'text-redacted-copy'
          || request.view === 'content-redacted-copy' || request.view === 'redaction-plan') {
        if (!ast) throw new Error('Open an unsigned and unencrypted PDF to redact text');
        signal?.throwIfAborted();
        const options=pdfTextRedactionOptions(ast.model);
        const sourceId=redactionSources.get(ast) ?? randomUUID();
        redactionSources.set(ast,sourceId);
        const prefix=sourceId+'/';
        if (request.view === 'text-redaction-options') return {...options,
          marks:options.marks.map((mark:{id:string})=>({...mark,id:prefix+mark.id}))};
        if (!strings(request.markIds) || request.markIds.some(id=>!id.startsWith(prefix))) {
          throw new Error('遮盖标记的文档或版本已变更，请重新选择。');
        }
        const markIds=request.markIds.map(id=>id.slice(prefix.length));
        const canvas = request.view !== 'text-redacted-copy' ? await drawing.context() : undefined;
        signal?.throwIfAborted();
        const plan=planPdfContentRedaction(ast,{markIds},engineOptions.environmentBonds,canvas,
          canvas?redactionLabelWriter(canvas):undefined);
        const coverage=plan.report.coverage.map((entry:{id:string})=>({...entry,id:prefix+entry.id}));
        const details={...plan.report,coverage,source:{documentId:ast.documentId,revision:ast.revision}};
        if (request.view==='redaction-plan') return {...details,stage:'planned'};
        const planned=materializePdfDocumentAst(plan.ast);
        const checks=await redactionChecks(planned,plan.ranges);
        if (checks.some(check=>check.remaining)) throw new Error('部分范围仍有可提取内容，未生成副本。');
        const bytes=compilePdfDocumentAst(plan.ast,{mode:'full',preservePageTree:false,filter:plan.filter});
        signal?.throwIfAborted();
        const {parsePdfDocumentAst}=await import('./engine/pdfRuntime/document/pdfDocumentAst.js');
        const reopened=parsePdfDocumentAst(bytes,{repairPageTree:false});
        const actual=await redactionChecks(reopened.model,plan.ranges);
        if (reopened.model.xref.revisions.length!==1 || reopened.pages.length!==ast.pages.length
          || pdfTextRedactionOptions(reopened.model).marks.length!==options.marks.length-markIds.length
          || actual.length!==checks.length || failedRedactionChecks(actual,checks).length) {
          throw new Error('脱敏副本的编译结果与计划不一致，未交付文件。');
        }
        signal?.throwIfAborted();
        return { ...details, stage:'compiled-and-reopened', checks, digest:createHash('sha256').update(bytes).digest('hex'),
          size: bytes.length, base64: bytes.toString('base64') };
      }
      if(request.view==='page-watermarks'||request.view==='page-decorations'){
        if(!ast||certification||legacyPageReorderOnly||access?.copy===false||access?.modify===false)
          throw new Error('当前 PDF 不允许管理水印。');
        const {pdfDecorationTargets}=await import('./engine/pdfRuntime/editing/pdfPageDecorations.js');
        return pdfDecorationTargets(ast.model,request.view==='page-watermarks'?'watermark':request.role,signal);
      }
      if (request.view==='page-label-draft') {
        if(!ast || certification || legacyPageReorderOnly || access?.modify===false)
          throw new Error('当前 PDF 不允许更改页标签。');
        const change=record(request.edit,'PDF 页标签');
        const {pageNumber,style,prefix,start}=change;
        if(change.operation!=='setPageLabelRange'||pageNumber!==request.page || typeof pageNumber!=='number'
          || !Number.isInteger(pageNumber) || pageNumber<1 || pageNumber>document.document.pages.length)throw new Error('请选择有效的起始页。');
        const {previewPdfDocumentAstCommand}=await import('./engine/pdfRuntime/editing/pdfDocumentSession.js');
        const {extractPdfPageLabels}=await import('./engine/pdfRuntime/document/pdfPageLabelStructure.js');
        signal?.throwIfAborted();
        const draft=previewPdfDocumentAstCommand(ast,{operation:'setPageLabelRange',pageNumber,style,prefix,start},engineOptions.environmentBonds);
        return {labels:extractPdfPageLabels(draft.model).pageLabels.filter(item=>item.rangePageNumber===pageNumber)};
      }
      if (request.view==='ocr-write-preview' || request.view==='page-decoration-draft' || request.view==='image-replacement-preview') {
        const recognizing=request.view==='ocr-write-preview';
        if(recognizing&&access?.copy===false)throw new Error('当前文档不允许识别。');
        const replacing=request.view==='image-replacement-preview';
        if (!ast || certification || legacyPageReorderOnly || access?.modify===false) {
          throw new Error(replacing ? '当前 PDF 不允许替换图片。' : '当前 PDF 不允许预览页面装饰。');
        }
        const edit=record(request.edit,replacing ? 'PDF 图片替换' : 'PDF 页面装饰');
        const page=request.page;
        const allowed=recognizing?['writeOcrTextLayer','writeOcrEditableBlocks']:replacing ? ['replaceImageOccurrence'] : ['appendText','setPageBackground','addImageWatermark','removePageWatermark','removePageDecoration'];
        if (typeof page!=='number' || !Number.isSafeInteger(page) || page<1 || page>document.document.pages.length
          || !allowed.includes(String(edit.operation))) {
          throw new RangeError(replacing ? 'PDF 图片替换范围无效。' : 'PDF 页面装饰预览范围无效。');
        }
        const {previewPdfDocumentAstCommand}=await import('./engine/pdfRuntime/editing/pdfDocumentSession.js');
        const cancel=signal ?? new AbortController().signal;
        cancel.throwIfAborted();
        if(recognizing&&(!isList(edit.pages)||edit.pages.length!==1||!isObject(edit.pages[0])||edit.pages[0].pageNumber!==page))
          throw new Error('请重新选择要预览的识别页。');
        const staged=previewPdfDocumentAstCommand(ast,recognizing?edit:{...edit,pageNumber:page,lastPage:page},engineOptions.environmentBonds);
        const projected=pdf.createPdfPreviewDocumentSourceFromAst(source.name,staged,optionsForRead);
        const projection=await projected.createPreviewSnapshot(resourceUrl,{pageOffset:page-1,pageLimit:1},0);
        const rendered=await raster(projection,async id=>{
          const asset=await projected.readImageResourceBuffer(id);
          return {mimeType:asset.mimeType,bytes:asset.buffer};
        },cancel,1280,1.7,true);
        return { image:rendered.canvas.toBuffer('image/png').toString('base64'),width:rendered.width,height:rendered.height,page };
      }
      if (request.view === 'inline-text-draft' || request.view==='text-format-preview') {
        const formatPreview=request.view==='text-format-preview';
        if (!ast || certification || legacyPageReorderOnly || access?.modify === false || access?.copy === false) {
          throw new Error('当前 PDF 不允许预览正文编辑。');
        }
        const edit = isObject(request.edit) ? request.edit : undefined;
        const page = edit?.pageNumber;
        if (!edit || typeof page !== 'number' || !Number.isSafeInteger(page) || page < 1 || page > document.document.pages.length) {
          throw new Error('请在当前 PDF 修订中重新选择可编辑的原生文字。');
        }
        const batch = edit.operation === 'batch';
        const ranges = batch ? edit.edits : [edit];
        if (!isList(ranges) || !ranges.every(isObject) || !ranges.length || ranges.length > 1000) throw new RangeError('PDF 文字预览的范围无效。');
        const edits = ranges.map((range: Record<string, unknown> | undefined) => {
          const target = isObject(range?.target) ? range.target : undefined;
          const operation = range?.operation;
          if (formatPreview) {
            if (operation!=='setTextStyle' || range?.pageNumber!==page || typeof target?.nodeId!=='string'
              || target.documentId!==ast.documentId || target.revision!==ast.revision || !Number.isSafeInteger(range.start)
              || !Number.isSafeInteger(range.end)) throw new Error('请重新选择要预览样式的正文范围。');
            return {operation,pageNumber:page,target,start:range.start,end:range.end,style:record(range.style,'PDF 文字格式')};
          }
          if (!batch && operation === 'appendText' && range && typeof range.text === 'string'
            && range.documentId === ast.documentId && range.revision === ast.revision
            && [range.x, range.y, range.fontSize].every(value => typeof value === 'number' && Number.isFinite(value))) {
            return { operation, pageNumber: page, documentId: range.documentId, revision: range.revision,
              x: range.x, y: range.y, fontSize: range.fontSize, text: range.text, boxWidth:range.boxWidth, boxHeight:range.boxHeight };
          }
          const replaceRanges=operation==='replaceText' && range?.text===undefined && isList(range?.replacements);
          if (!range || (operation !== 'replaceText' && (batch || operation !== 'setTextBlockGeometry'))
            || (!replaceRanges && typeof range.text !== 'string') || range.pageNumber !== page || typeof target?.nodeId !== 'string'
            || target.documentId !== ast.documentId || target.revision !== ast.revision) {
            throw new Error('请在当前 PDF 修订中重新选择可编辑的原生文字。');
          }
          if (operation==='replaceText') {
            // Preview the same AST operation as the commit. A fixed-position edit
            // needs the actual half-open range and the original advances.
            return {operation,pageNumber:page,target,flow:range.flow,start:range.start,end:range.end,...(replaceRanges
              ? {replacements:range.replacements} : {text:range.text})};
          }
          return { operation, pageNumber: page, target, text: range.text, runTexts:range.runTexts,
            ...(range.dy!==undefined ? {dy:range.dy} : {}) };
        });
        const { previewPdfDocumentAstCommand } = await import('./engine/pdfRuntime/editing/pdfDocumentSession.js');
        signal?.throwIfAborted();
        const staged = previewPdfDocumentAstCommand(ast, (batch ? { operation: 'batch', edits } : itemAt(edits, 0)), engineOptions.environmentBonds);
        const projection = pdf.createPdfPreviewDocumentSourceFromAst(source.name, staged, optionsForRead);
        const url = (filePath: string, resource: string) =>
          resourceUrl(filePath, assetPrefix(ast)+resource);
        const draft = await projection.createPreviewSnapshot(formatPreview ? resourceUrl : url,
          { pageOffset: page - 1, pageLimit: 1, textGeometry:'layout' }, 0);
        signal?.throwIfAborted();
        if (formatPreview) {
          const cancel=signal ?? new AbortController().signal;
          const {canvas}=await raster(draft,async id=>{
            const asset=await projection.readImageResourceBuffer(id);
            return {bytes:asset.buffer,mimeType:asset.mimeType};
          },cancel,1600,2,true);
          return {page,image:canvas.toBuffer('image/png').toString('base64')};
        }
        return draft;
      }
      if (request.view === 'redaction-preview') {
        if (!ast || typeof request.annotationId !== 'string' || typeof request.page !== 'number') throw new Error('Choose a PDF redaction mark');
        const { applyPdfDocumentAstMutation } = await import('./engine/pdfRuntime/document/pdfDocumentAst.js');
        const draft = planPdfRedactionAppearancePreview(ast.model, request.page, request.annotationId);
        const projected = pdf.createPdfPreviewDocumentSourceFromAst(source.name,
          applyPdfDocumentAstMutation(ast, draft.mutation), optionsForRead);
        const window = { pageOffset: request.page - 1, pageLimit: 1 };
        const cancel = signal ?? new AbortController().signal;
        const render = async (from: typeof document) => raster(await from.createPreviewSnapshot(resourceUrl, window, 0), async id => {
          const image = await from.readImageResourceBuffer(id);
          return { mimeType: image.mimeType, bytes: image.buffer };
        }, cancel, 1480, 2, true);
        const before = await render(document);
        const proposed = await render(projected);
        if (draft.label) paintRedactionLabel(proposed.canvas, proposed, pdfPageUserSpaceTransform(draft.page), draft.polygons, draft.label);
        cancel.throwIfAborted();
        return { before: before.canvas.toBuffer('image/png').toString('base64'), preview: proposed.canvas.toBuffer('image/png').toString('base64'),
          appearance: draft.appearance, page: request.page };
      }
      if (request.view === 'scan-preview' || request.view === 'scan-prepare') {
        if (!ast || typeof request.page !== 'number') throw new Error('Open the PDF in edit mode and choose a scan page');
        const cancel=signal ?? new AbortController().signal;
        const filter=scanFilter(request.filter);
        const draft=await scanCommands(document,drawing,request.page,filter,request.image,request.region,cancel);
        const {commands,originalBytes,outputBytes,removed}=draft;
        if (request.view === 'scan-prepare') return {commands, edits:commands.map(pdfEditorIntent), originalBytes,outputBytes,removed};
        const { previewPdfDocumentAstCommand }=await import('./engine/pdfRuntime/editing/pdfDocumentSession.js');
        const next = commands.length ? previewPdfDocumentAstCommand(ast, { kind:'document.batch', commands }) : ast;
        const projected = pdf.createPdfPreviewDocumentSourceFromAst(source.name, next, optionsForRead);
        const readAsset=(from:typeof document)=>async (id:string)=>{
          const image=await from.readImageResourceBuffer(id);
          return {mimeType:image.mimeType,bytes:image.buffer};
        };
        const before=await raster(draft.snapshot,readAsset(document),cancel,1150,1.65,true);
        const afterSnapshot=await projected.createPreviewSnapshot(resourceUrl,{pageOffset:request.page-1,pageLimit:1},0);
        const after=await raster(afterSnapshot,readAsset(projected),cancel,1150,1.65,true);
        return { before:before.canvas.toBuffer('image/png').toString('base64'), after:after.canvas.toBuffer('image/png').toString('base64'),
          beforeSize:[before.canvas.width,before.canvas.height],afterSize:[after.canvas.width,after.canvas.height],originalBytes,outputBytes,removed };
      }
      if (request.view === 'scan-export') {
        const cancel=signal??new AbortController().signal;
        const {dpi,turn=0,crop=[0,0,0,0],background='white',color='sRGB',imageFormat='png',quality=92}=request;
        const scan=request.mode==='scan';
        if(scan){
          if(protectedPdf||signedPdf||certification||legacyPageReorderOnly||access?.copy===false)
            throw new Error('仅可从允许复制且未加密、无签名的 PDF 生成扫描版副本。');
          if(dpi===undefined||imageFormat!=='png'||background!=='white')throw new Error('扫描版副本需要白色背景的 PNG 页面及分辨率。');
        }
        if (!scan&&(request.mode!=='page' || dpi===undefined)) {
          if (request.background!==undefined || request.color!==undefined || request.imageFormat!==undefined || request.quality!==undefined)
            throw new Error('请指定整页输出及分辨率。');
          return exportScanImages(document,request,raster,cancel);
        }
        if(imageFormat!=='png'&&imageFormat!=='jpeg')throw new Error('请选择 PNG 或 JPEG。');
        if(imageFormat==='jpeg'&&background!=='white')throw new Error('JPEG 需要白色背景。保留透明度请选择 PNG。');
        if(imageFormat==='png'&&request.quality!==undefined || typeof quality!=='number'||!Number.isInteger(quality)||quality<1||quality>100)
          throw new Error('仅 JPEG 支持 1 到 100 的整数品质。');
        if ((background!=='white'&&background!=='transparent')||(color!=='sRGB'&&color!=='gray'))
          throw new RangeError('请选择支持的页面背景和色彩模式。');
        if (typeof dpi!=='number' || !Number.isSafeInteger(dpi) || dpi<36 || dpi>600 || typeof turn!=='number'
          || ![0,90,180,270].includes(turn) || !isBox(crop)
          || crop.some(value=>!Number.isFinite(value) || value<0 || value>14400)) throw new RangeError('请检查分辨率、裁剪范围和旋转角度。');
        const scale=dpi/72;
        const render=async(page:number)=>{
          const preview=await document.createPreviewSnapshot(resourceUrl,{pageOffset:page-1,pageLimit:1},0);
          const selected=itemAt(preview.pages, 0);
          const w=Math.ceil(selected.width*scale),h=Math.ceil(selected.height*scale);
          if (w*h>48_000_000 || Math.max(w,h)>16000) throw new RangeError('页面像素过多，请降低导出分辨率。');
          const [left=0,top=0,right=0,bottom=0]=crop.map(value=>Math.round(value*scale));
          const width=w-left-right,height=h-top-bottom;
          if (width<1 || height<1) throw new RangeError('裁剪超出了页面边界。');
          const {canvas,createCanvas}=await raster(preview,async id=>{
            const image=await document.readImageResourceBuffer(id);
            return {mimeType:image.mimeType,bytes:image.buffer};
          },cancel,16000,scale);
          const output=createCanvas(turn%180 ? height : width,turn%180 ? width : height);
          const ctx=output.getContext('2d');
          if (background==='white') {
            ctx.fillStyle='#fff';
            ctx.fillRect(0,0,output.width,output.height);
          }
          ctx.translate(output.width/2,output.height/2);
          ctx.rotate(turn*Math.PI/180);
          ctx.drawImage(canvas,left,top,width,height,-width/2,-height/2,width,height);
          if (color==='gray') {
            ctx.setTransform(1,0,0,1,0,0);
            for (let y=0;y<output.height;y+=128) {
              cancel.throwIfAborted();
              const band=ctx.getImageData(0,y,output.width,Math.min(128,output.height-y));
              const values=band.data;
              for (let i=0;i<values.length;i+=4) {
                const gray=Math.round(.2126*itemAt(values, i)+.7152*itemAt(values, i+1)+.0722*itemAt(values, i+2));
                values[i]=values[i+1]=values[i+2]=gray;
              }
              ctx.putImageData(band,0,y);
            }
          }
          cancel.throwIfAborted();
          const jpeg=imageFormat==='jpeg';
          const bytes=jpeg?pdfJpegDensity(output.toBuffer('image/jpeg',quality),dpi):pdfPngDensity(output.toBuffer('image/png'),dpi);
          return {bytes,mimeType:jpeg?'image/jpeg':'image/png',width:output.width,height:output.height};
        };
        if(scan){
          const {rasterPdfCopy}=await import('./scan-copy.js');
          const name=source.name.replace(/\.pdf$/iu,'')+'-scan.pdf';
          return rasterPdfCopy(drawing,ocr,request,name,dpi,readingTree.pages.length,render,cancel);
        }
        return exportScanImages(document,request,raster,cancel,render);
      }
      if (request.view === 'search' || request.view === 'search-matches') {
        const unreadable: number[] = [];
        const selected=request.page;
        if (selected!==undefined && (typeof selected!=='number' || !Number.isSafeInteger(selected) ||
            selected<1 || selected>readingTree.pages.length)) throw new RangeError('请选择有效的 PDF 搜索页。');
        const first=selected??1,last=selected??readingTree.pages.length;
        const search = request.view === 'search-matches' ? { truncated:false, ...(signal !== undefined && { signal }),remaining:10000,matchCase:request.matchCase===true,wholeWord:request.wholeWord===true } : undefined;
        const matches:ReturnType<typeof document.readTextPages>=[];
        if(typeof request.query==='string'&&request.query.trim()){
          for(let start=first;start<=last;start+=4){
            if(start>first)await new Promise<void>(resolve=>setImmediate(resolve));
            signal?.throwIfAborted();
            if(ast&&native?.ast?.()!==ast)throw new Error('PDF 版本已变更，请重新搜索。');
            const pages=Array.from({length:Math.min(4,last-start+1)},(_,n)=>start+n);
            if(search)search.remaining=10000-matches.length;
            matches.push(...document.readTextPages(request.query,pages,unreadable,search));
            if(search?.truncated)break;
          }
        }
        const scope=selected!==undefined && access?.copy!==false ? {
          page:selected,pageId:itemAt(readingTree.pages, selected-1).meta.nodeId,revision:readingTree.revision,
          label:document.document.structure.pageLabels?.[selected-1]?.label??String(selected)
        } : {};
        return { ...scope,matches: access && !access.copy ? matches.map((match: { page:number; source?:string; range?:number[] }) =>
            ({ page:match.page,source:match.source,...(search ? { range:match.range } : {}) })) : matches,
          ...(search?.truncated ? { truncated:true } : {}),
          ...(unreadable.length ? { unreadable } : {}) };
      }
      if (request.view === 'text-block-layout' || request.view === 'text-style-source' || request.view==='text-font-replacement') {
        const {PdfDocumentModel}=await import('./engine/pdfRuntime/document/pdfDocumentModel.js');
        const {planPdfTextStyle}=await import('./engine/pdfRuntime/editing/pdfTextStyleEditing.js');
        if (!(model instanceof PdfDocumentModel)) throw new Error('请以编辑模式打开 PDF 以预览文字排版。');
        signal?.throwIfAborted();
        const command = record(request.edit ?? request.command, 'PDF 文字预览');
        if (request.view==='text-font-replacement') {
          if (!ast || certification || legacyPageReorderOnly || access?.modify===false || access?.copy===false) {
            throw new Error('当前 PDF 不允许预览替代字体。');
          }
          const { resolvePdfEditorSelection }=await import('./engine/pdfRuntime/editing/pdfDocumentEditor.js');
          const resolved=resolvePdfEditorSelection(ast,{...command,operation:'replaceTextWithFont'});
          if (resolved.kind!=='pdf.replaceTextWithFont') throw new TypeError('Expected a PDF font replacement');
          const measured=planPdfTextStyle(model,resolved,engineOptions.environmentBonds,'replacement').replacement;
          if (measured?.fits && resolved.replacement?.missingOnly) {
            const {previewPdfDocumentAstCommand}=await import('./engine/pdfRuntime/editing/pdfDocumentSession.js');
            previewPdfDocumentAstCommand(ast,{...command,operation:'replaceTextWithFont'});
          }
          return measured;
        }
        const { isPdfCommand }=await import('./engine/pdfRuntime/editing/pdfCommandInputs.js');
        const style={...command,kind:request.view==='text-block-layout'?'pdf.reflowTextBlock':'pdf.setTextStyle'};
        if(!isPdfCommand(style)) throw new TypeError('请选择有效的 PDF 文字格式范围。');
        if(style.kind==='pdf.reflowTextBlock') return planPdfTextStyle(model,style,engineOptions.environmentBonds,'layout').layout;
        if(style.kind==='pdf.setTextStyle') return planPdfTextStyle(model,style,engineOptions.environmentBonds,'style').captured;
        throw new TypeError('请选择有效的 PDF 文字排版操作。');
      }
      if (request.view === 'text') return { pages: document.readTextPages(undefined, request.pageNumbers) };
      if (request.view === 'form-data') return { xfdf: document.readFormData() };
      if (request.view === 'annotation-data') {
        const {pageNumbers, annotationIds} = request;
        if (!isList(pageNumbers) || !pageNumbers.every((n): n is number => typeof n === 'number' && Number.isSafeInteger(n)))
          throw new RangeError('PDF annotation export requires valid selected pages');
        if (annotationIds !== undefined && (!isList(annotationIds) || !annotationIds.every((id):id is string => typeof id === 'string')))
          throw new RangeError('PDF annotation export selection no longer exists');
        const data=document.readAnnotationData({
          pageNumbers,...(annotationIds !== undefined && { annotationIds }),includeThreads:request.includeThreads===true,preview:request.preview===true,
        });
        return typeof data==='string'?{xfdf:data}:data;
      }
      if (request.view==='annotation-import-preview') {
        if (!ast || access?.annotate===false) throw new Error('当前 PDF 不允许导入批注。');
        const {previewPdfAnnotationImport}=await import('./engine/pdfRuntime/editing/pdfAnnotationInterchange.js');
        signal?.throwIfAborted();
        const {dataBase64, pageNumbers} = request;
        if (typeof dataBase64 !== 'string') throw new TypeError('A supported XFDF annotation file is required');
        if (pageNumbers !== undefined && (!isList(pageNumbers) || !pageNumbers.every((n):n is number => typeof n==='number')))
          throw new RangeError('Choose the XFDF annotation pages to import');
        return previewPdfAnnotationImport(ast.model,{dataBase64,...(pageNumbers !== undefined && { pageNumbers })});
      }
      const page = request.page;
      const options = typeof page === 'number' ? {
        pageOffset: Math.max(0, page - 1), pageLimit: 1,
        // Reading-mode highlights and suggestions need exact glyph advances
        // even when editable path and image hit targets are not requested.
        ...(request.view==='workbench' && access?.copy!==false ? {textGeometry:true} : {}),
        ...(request.textHitGeometry === true && (!access || native) ? { textHitGeometry:true } : {}),
      } : {};
      if (request.view === 'pdf-pptx-layers') {
        if (access?.copy === false) throw new Error('当前 PDF 的用户权限不允许复制或导出内容。');
        if (typeof page !== 'number' || !Number.isSafeInteger(page) || page < 1 || page > document.document.pages.length) {
          throw new RangeError('请选择有效的 PDF 页码。');
        }
        const cancel = signal ?? new AbortController().signal;
        cancel.throwIfAborted();
        const {pdfPptxLayers} = await import('./pptx-layers.js');
        const content = await document.createPreviewSnapshot(resourceUrl, options, 0);
        const {background,labels} = pdfPptxLayers(record(content.pages[0],'PDF page'),Number(request.scale));
        const {canvas} = await raster({...content,pages:[background]},async id=>{
          const image=await document.readImageResourceBuffer(id);
          if(image)return {mimeType:image.mimeType,bytes:image.buffer};
          return undefined;
        },cancel,1400,2);
        return {labels,bytes:canvas.toBuffer('image/png')};
      }
      if (request.view === 'ocr-block-prepare') {
        if (!model) throw new Error('Open the PDF in edit mode to write recognized text');
        if (request.blockRef !== undefined) {
          if (typeof page !== 'number' || typeof request.blockRef !== 'string' || typeof request.text !== 'string') {
            throw new RangeError('Invalid PDF OCR block edit');
          }
          const command = { kind: 'pdf.editOcrBlock' as const, pageNumber: page, blockRef: request.blockRef, text: request.text };
          const plan = planPdfOcrBlockEdit(model, command);
          const prepared: Pdf2DocumentEditCommand = { ...command, glyphs: editableOcrGlyphs(plan.runs.map(run => run.text), engineOptions.environmentBonds) };
          return { command: prepared, edit: pdfEditorIntent(prepared) };
        }
        const plan = planPdfOcrPages(model, request.pages);
        const glyphs = editableOcrGlyphs(plan.flatMap(({ runs }) => runs.map(run => run.text)), engineOptions.environmentBonds);
        const cancel = signal ?? new AbortController().signal;
        const pages: Extract<Pdf2DocumentEditCommand,{kind:'pdf.writeOcrEditableBlocks'}>['pages'] = [];
        for (const { pageNumber, region, runs, candidateId } of plan) {
          cancel.throwIfAborted();
          const snapshot = await document.createPreviewSnapshot(resourceUrl, { pageOffset: pageNumber - 1, pageLimit: 1 }, 0);
          const { canvas, width, height } = await raster(snapshot, async id => {
            const image = await document.readImageResourceBuffer(id);
            return { mimeType: image.mimeType, bytes: image.buffer };
          }, cancel, 1700, 2, true);
          const image = canvas.getContext('2d').getImageData(0, 0, canvas.width, canvas.height);
          pages.push({ pageNumber, ...(region !== undefined && { region }), ...(candidateId?{candidateId}:{}), runs: runs.map(run => ({ ...run, ...editableOcrColors(image, run.rect, width, height,region,runs) })) });
        }
        const prepared: Pdf2DocumentEditCommand = { kind: 'pdf.writeOcrEditableBlocks', pages, glyphs };
        return { command: prepared, edit: pdfEditorIntent(prepared) };
      }
      if (request.view === 'ocr') {
        if (typeof page !== 'number' || !Number.isSafeInteger(page) || page < 1 || page > document.document.pages.length) {
          throw new RangeError('Select a valid PDF page for local text recognition');
        }
        const cancel = signal ?? new AbortController().signal;
        const content = await document.createPreviewSnapshot(resourceUrl, {...options,textGeometry:true}, 0);
        const rendered = await raster(content, async id => {
          const image = await document.readImageResourceBuffer(id);
          return image ? { bytes: image.buffer, mimeType: image.mimeType } : undefined;
        }, cancel, 2600, 3, true);
        const { canvas, width, height, createCanvas } = rendered;
        const {native:existingNative,existing,images,overlap}=pdfOcrCoverage(rendered.page);
        let crop = canvas;
        let region: [number, number, number, number] = [0, 0, width, height];
        if (request.region !== undefined) {
          if (!isBox(request.region)
            || request.region[2] <= request.region[0] || request.region[3] <= request.region[1]) throw new TypeError('Select a PDF image region');
          const [left, lower, upperX, upperY] = transformPdfOcrBox(request.region, pdfPageUserSpaceTransform(readPdfPageGeometry(rendered.page)));
          const x = Math.max(0, Math.floor(left / width * canvas.width));
          const y = Math.max(0, Math.floor((height - upperY) / height * canvas.height));
          const right = Math.min(canvas.width, Math.ceil(upperX / width * canvas.width));
          const bottom = Math.min(canvas.height, Math.ceil((height - lower) / height * canvas.height));
          if (right-x < 4 || bottom-y < 4) throw new RangeError('Select a larger OCR image region');
          crop = createCanvas(right-x, bottom-y);
          crop.getContext('2d').drawImage(canvas, x, y, right-x, bottom-y, 0, 0, right-x, bottom-y);
          region = [x / canvas.width * width, height - bottom / canvas.height * height,
            right / canvas.width * width, height - y / canvas.height * height];
        }
        const extracting=request.extractRegion===true;
        if(extracting && request.region===undefined)throw new Error('请先框选 PDF 页内区域。');
        if(extracting && !images && existingNative.length) {
          const selection=pdfRegionText(existingNative,[],region);
          if(selection.nativeCount)return selection;
        }
        const prepared=prepareOcrInput(crop,createCanvas,rendered.page,region,request.preprocess,cancel);
        const {input}=prepared;
        const languages=request.languages ?? [];
        if(!strings(languages)) throw new TypeError('无效的 OCR 语言列表。');
        let engineRevision=0,systemVersion='';
        const recognized=await ocr.recognize(input,languages,prepared.bounds,cancel,true,info=>{
          engineRevision=info.revision; systemVersion=info.system;
        });
        cancel.throwIfAborted();
        if(native && native.ast?.()!==ast) throw new Error('PDF 已修改，请重新识别');
        const {runs,skippedNative}=removeRecognizedNativeText(prepared.project(recognized),existingNative);
        if(extracting)return pdfRegionText(existingNative,runs,region);
        const branch=attachOcrCandidates(ast ?? await readOnlyTree(source),page,runs,{
          inputSha256:createHash('sha256').update(input).digest('hex'),width:prepared.width,height:prepared.height,
          preprocess:prepared.preprocess,pixelTransform:prepared.pixelTransform,
          wholePage:request.region===undefined,languages:languages,region,userToPage:[...pdfPageUserSpaceTransform(readPdfPageGeometry(rendered.page))],
          rotation:Number(rendered.page.rotation??0),engine:'Apple Vision',version:'VNRecognizeTextRequest '+engineRevision,
          engineRevision,systemVersion,platform:'Darwin '+osRelease(),images:imagePlacements(rendered.page.images,rendered.page.renderOps),
        });
        const proofs:Record<number,string>={};
        if(request.reviewDigits===true) {
          const sx=canvas.width/width,sy=canvas.height/height;
          for(const {lineId,rect,sensitive} of branch.runs) {
            if(!sensitive)continue;
            cancel.throwIfAborted();
            const left=Math.max(0,Math.floor(rect[0]*sx)-6),right=Math.min(canvas.width,Math.ceil(rect[2]*sx)+6);
            const top=Math.max(0,Math.floor((height-rect[3])*sy)-6),bottom=Math.min(canvas.height,Math.ceil((height-rect[1])*sy)+6);
            const w=right-left,h=bottom-top;
            if(w<=0 || h<=0)throw new Error('无法定位需要确认的原始图像。');
            const ratio=Math.min(1,1400/w,240/h);
            const sample=createCanvas(Math.max(1,Math.round(w*ratio)),Math.max(1,Math.round(h*ratio)));
            sample.getContext('2d').drawImage(canvas,left,top,w,h,0,0,sample.width,sample.height);
            proofs[lineId]=sample.toBuffer('image/png').toString('base64');
          }
        }
        return {pageNumber:page,...(request.region===undefined ? {} : {region}),...branch,
          ...(request.reviewDigits===true?{proofs}:{}),
          coverage:{native:existingNative.length,existing,images,skippedNative,overlap:runs.filter(run=>overlap(run.rect)).length}};
      }
      try {
        return await snapshot(options);
      } catch (error) {
        if (request.view !== 'workbench' || typeof page !== 'number') throw error;
        signal?.throwIfAborted();
        // The reader mounts from the page metadata and retries each page separately.
        const metadata = await snapshot({ pageLimit:0 });
        return { ...metadata, unreadablePage:{ pageNumber:page, message:error instanceof Error ? error.message : String(error) } };
      }
    },
    async asset({ source, native }, resource) {
      const ast = sessionAst(native?.ast?.());
      const model = ast?.model;
      const display=resource.startsWith('pdf-revision:');
      if (display) {
        const prefix=assetPrefix(ast ?? await readOnlyTree(source));
        if (!resource.startsWith(prefix)) throw new Error('PDF 画面资源已过期，请刷新页面。');
        resource = resource.slice(prefix.length);
      }
      const protectedPdf = model?.security.encrypted ? model : protectedModels.get(source);
      if (resource.startsWith('attachment-thumbnail:') || resource.startsWith('collection-folder-thumbnail:')) {
        if (protectedPdf && !summarizePdfAccess(protectedPdf)?.copy) throw new Error('当前 PDF 的用户权限不允许预览附件。');
        const readable = model ?? (await readOnlyTree(source)).model;
        const readThumbnail = resource.startsWith('attachment-thumbnail:') ? readPdfAttachmentThumbnail : readPdfCollectionFolderThumbnail;
        const thumbnail = readThumbnail(readable,resource,engineOptions.environmentBonds);
        return thumbnail ? { bytes: thumbnail.bytes, mimeType:'image/png' } : undefined;
      }
      if (resource.startsWith('embedded-media:')) {
        if (protectedPdf && !summarizePdfAccess(protectedPdf)?.copy) throw new Error('当前 PDF 的用户权限不允许导出嵌入媒体。');
        return readPdfEmbeddedMediaResource(model ?? (await readOnlyTree(source)).model,resource);
      }
      if (resource.startsWith('pdf-attachment:') || resource.startsWith('embedded-file:') || resource.startsWith('file-attachment:')) {
        if (protectedPdf && !summarizePdfAccess(protectedPdf)?.copy) throw new Error('当前 PDF 的用户权限不允许导出附件。');
        const current=ast ?? await readOnlyTree(source);
        const id=attachmentResources.resolve(current,resource);
        return readPdfAttachmentResource(current.model,id,source.name);
      }
      const pdf = await import('./engine/pdfRuntime/pdfEngine.js');
      if (!display && protectedPdf && !summarizePdfAccess(protectedPdf)?.copy)
        throw new Error('当前 PDF 的用户权限不允许提取图像。');
      const reader = pdf.createPdfPreviewDocumentSourceFromAst(source.name, ast ?? await readOnlyTree(source), engineOptions, Boolean(ast));
      const image = await reader.readImageResourceBuffer(resource);
      return image ? { bytes: image.buffer, mimeType: image.mimeType } : undefined;
    },
    async render(_page, projected, asset, signal) {
      const { canvas } = await raster(record(await projected()), asset, signal, 1400, 2);
      return { bytes: canvas.toBuffer('image/png'), mimeType: 'image/png' };
    },
  };
  return Object.assign(new PdfFormat(driver,readOnlyTree), {
    async rasterPrintedPdf(bytes: Uint8Array, plan: readonly import('@mokrew/contracts/document-engine').PrintedPage[], signal: AbortSignal) {
      if (!plan.length || plan.length > 40) throw new RangeError('Choose up to 40 printed pages.');
      const { createPdfPreviewDocumentSource } = await import('./engine/pdfRuntime/pdfEngine.js');
      const source = createPdfPreviewDocumentSource('Word printed pages.pdf', bytes, engineOptions);
      if (source.document?.pages.length !== plan.length) throw new Error('The print page layout changed.');
      const results: { label: string; base64: string; }[] = [];
      for (const [pageOffset, page] of plan.entries()) {
        signal.throwIfAborted();
        const content = await source.createPreviewSnapshot(resourceUrl, { pageOffset, pageLimit: 1 }, 0);
        const { canvas } = await raster(content, async id => {
          const image = await source.readImageResourceBuffer(id);
          return image ? { mimeType: image.mimeType, bytes: image.buffer } : undefined;
        }, signal, 2600, 2, true);
        results.push({ label: page.label, base64: canvas.toBuffer('image/png').toString('base64') });
      }
      return results;
    },
  });
}
