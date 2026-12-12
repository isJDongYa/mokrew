import { createRequire } from 'node:module';
import { createHash } from 'node:crypto';
import { record } from '@mokrew/contracts/schema';
import type { CanvasEnvironment, FileEnvironment, ProcessEnvironment } from '@mokrew/contracts/environment';
import { replacePdfImageUrls } from '@mokrew/document/canvas/images';
import { NativeFormat, resourceUrl } from '@mokrew/document/native';
import type { NativeSession } from '@mokrew/document/native';
import { imageRecognition } from '@mokrew/document/canvas/image-recognition';
import { pdfPageUserSpaceTransform, pdfPageViewportSize } from './engine/pdfRuntime/geometry/pdfPageGeometry.js';
import { createPdfCleanCopy, pdfCleanCopyOptions } from './engine/pdfRuntime/editing/pdfCleanCopy.js';
import { materializePdfDocumentAst } from './engine/pdfRuntime/document/pdfDocumentCompiler.js';
import { rewritePdfDocument } from './engine/pdfRuntime/document/pdfFullRewrite.js';
import { planPdfContentRedaction, verifyRedactedPage, pdfTextRedactionOptions } from './engine/pdfRuntime/editing/pdfRedactedCopy.js';
import { previewPdfFormImport } from './engine/pdfRuntime/editing/pdfFormInterchange.js';
import { paintRedactionLabel } from './redaction-preview.js';
import { planPdfRedactionAppearancePreview } from './engine/pdfRuntime/editing/pdfRedactionAppearancePreview.js';
import { editableOcrColors, editableOcrGlyphs } from './ocr-editable.js';
import { pdfOcrCoverage, removeRecognizedNativeText } from './ocr-native-text.js';
import { planPdfOcrBlockEdit, planPdfOcrLayers, transformPdfOcrBox } from './engine/pdfRuntime/editing/pdfOcrTextLayer.js';
import { scanFilter } from './scan-filters.js';
import { exportScanImages, scanCommands, pdfPngDensity } from './scan-pages.js';
import { comparePdfPages, tokenizePdfComparison } from './compare.js';
import type { CapturedPdfPage } from './compare.js';
import { pdfExternalXrefRequiredCode, pdfPasswordRequiredCode } from '@mokrew/contracts/pdf-protection';
import type { OpenDocument } from '@mokrew/contracts/document-engine';
import { loadProtectedPdfForReading, summarizePdfAccess } from './engine/pdfRuntime/document/pdfDocumentAccess.js';
import type { PdfDocumentModel } from './engine/pdfRuntime/document/pdfDocumentModel.js';
import type { createPdfDocumentAst } from './engine/pdfRuntime/document/pdfDocumentAst.js';
import { inspectSelectedPdfProfile } from './engine/pdfRuntime/document/pdfSelectedProfileInspection.js';
import { selectPdfProofProfile } from './engine/pdfRuntime/document/pdfProofProfile.js';
import type { pdfOverprintProof } from './overprint-proof.js';
import { readPdfAttachmentResource, readPdfAttachmentThumbnail } from './engine/pdfRuntime/document/pdfAttachmentStructure.js';
import { readPdfCollectionFolderThumbnail } from './engine/pdfRuntime/document/pdfAttachmentCollection.js';
import { readPdfEmbeddedMediaResource } from './engine/pdfRuntime/document/pdfSpecialAnnotationStructure.js';
import { readPdfAlternatePresentation } from './engine/pdfRuntime/document/pdfAlternatePresentation.js';
import type { pdfFastWebCopy } from './fast-web-copy.js';
import type { pdfConformanceCopy } from './pdf-conformance-copy.js';
import { pdfEditorIntent } from './engine/pdfRuntime/editing/pdfDocumentEditor.js';

type PdfAst = ReturnType<typeof createPdfDocumentAst>;

export function create(drawing: CanvasEnvironment, files: Pick<FileEnvironment, 'existsSync' | 'readFileSync'>,
  processes: Pick<ProcessEnvironment, 'spawn'>, fastWeb?:ReturnType<typeof pdfFastWebCopy>, overprint?:ReturnType<typeof pdfOverprintProof>,
  conformance?:ReturnType<typeof pdfConformanceCopy>) {
  const moduleResolver = { createRequire };
  const engineOptions = { environmentBonds: {
    requireById: (id: string) => {
      if (id === 'mokrew.trait.environment.filesystem') return files;
      if (id === 'mokrew.trait.environment.module') return moduleResolver;
      return undefined;
    },
  } };
  const protectedModels = new WeakMap<OpenDocument, NonNullable<ReturnType<typeof loadProtectedPdfForReading>>>();
  const signedModels = new WeakMap<OpenDocument, NonNullable<ReturnType<typeof loadProtectedPdfForReading>>>();
  const ocr = imageRecognition(processes.spawn, files.existsSync);
  async function raster(content: Record<string, unknown>, resource: (id: string) => Promise<{ bytes: Uint8Array; mimeType: string } | undefined>,
    signal: AbortSignal, maxDimension: number, maxScale: number, whitePaper = false) {
    const page = Array.isArray(content.pages) ? record(content.pages[0], 'PDF 页面') : {};
    if (typeof page.width !== 'number' || typeof page.height !== 'number') throw new Error('PDF 页面不可用');
    const [{ createCanvas, Image, DOMMatrix }, { renderPdfPageToCanvas }] = await Promise.all([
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
      canvas, page: prepared, renderResources: content.renderResources, scale, signal,
      browserRuntime: { window: { Image, DOMMatrix, DOMException }, document: { createElement: () => createCanvas(1, 1) } },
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
  return Object.assign(new NativeFormat('pdf', {
    originalIfUnchanged: true,
    async open(source) {
      const { name, bytes, password, pdfRecipient, pdfExternalXrefFiles } = source;
      delete source.pdfRecipient;
      const engine = await import('./engine/pdfRuntime/editing/pdfDocumentSession.js');
      if (pdfRecipient) {
        if (pdfExternalXrefFiles?.size) throw new Error('带外部交叉引用流的 PDF 暂不支持证书解锁。');
        const { model, native, signed } = await engine.openPdf2CertificateProtectedSession(name, bytes, pdfRecipient, { ...engineOptions, documentId:source.id });
        if (native) return native as unknown as NativeSession;
        protectedModels.set(source, model);
        if (signed) signedModels.set(source, model);
        return;
      }
      try {
        return engine.createPdf2DocumentSession(name, bytes, {...engineOptions, documentId:source.id, password,
          externalXrefFiles: pdfExternalXrefFiles}) as unknown as NativeSession;
      }
      catch (error) {
        if (!Buffer.from(bytes).includes(Buffer.from('%PDF-'))) throw error;
        if (pdfExternalXrefFiles?.size || error instanceof Error && 'code' in error
          && (error.code === pdfPasswordRequiredCode || error.code === pdfExternalXrefRequiredCode)) throw error;
        if (error instanceof Error && 'code' in error && error.code === 'PDF_SIGNED_EDITING_BLOCKED') {
          const certified = await engine.openPdf2CertifiedAnnotationSession(name,bytes,{ ...engineOptions, documentId:source.id }).catch(()=>undefined);
          if (certified) return certified as unknown as NativeSession;
          const { parsePdfDocumentModel } = await import('./engine/pdfRuntime/document/pdfDocumentModel.js');
          const model = loadProtectedPdfForReading(bytes, password) ?? parsePdfDocumentModel(Buffer.from(bytes));
          signedModels.set(source,model);
          if (model.security.encrypted) protectedModels.set(source,model);
          return;
        }
        const protectedPdf = loadProtectedPdfForReading(bytes, password);
        if (protectedPdf) protectedModels.set(source, protectedPdf);
      }
    },
    async projection({ source, native }, request, signal) {
      if (request.view === 'ocr-languages') return ocr.languages(signal);
      const pdf = await import('./engine/pdfRuntime/pdfEngine.js');
      const signedPdf = signedModels.get(source);
      const certifiedAnnotationsOnly = native && 'certifiedAnnotationsOnly' in native && native.certifiedAnnotationsOnly === true;
      const legacyPageReorderOnly = native && 'legacyPageReorderOnly' in native && native.legacyPageReorderOnly === true;
      const ast = native?.ast?.() as PdfAst | undefined;
      const model = ast?.model as PdfDocumentModel | undefined;
      const protectedPdf = model?.security.encrypted ? model : protectedModels.get(source);
      const access = protectedPdf ? summarizePdfAccess(protectedPdf) : undefined;
      if (request.view === 'pdf-agent-ast') {
        signal?.throwIfAborted();
        if (access?.copy === false) throw new Error('当前 PDF 的用户权限不允许读取文档内容。');
        const { readPdfAgentAst } = await import('./engine/pdfRuntime/document/pdfAgentAst.js');
        let snapshot = ast;
        if (!snapshot) {
          const { createPdfDocumentAst, parsePdfDocumentAst } = await import('./engine/pdfRuntime/document/pdfDocumentAst.js');
          const readOnlyModel = signedPdf ?? protectedPdf;
          const options = { documentId:source.id, repairPageTree:false };
          snapshot = readOnlyModel ? createPdfDocumentAst(readOnlyModel, options)
            : parsePdfDocumentAst(source.bytes, { ...options, externalXrefFiles:source.pdfExternalXrefFiles });
        }
        signal?.throwIfAborted();
        return readPdfAgentAst(snapshot, request.selector);
      }
      if (request.view === 'security') return { encrypted: Boolean(protectedPdf), ...(access ? {access} : {}),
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
        if (!native || !fastWeb || protectedPdf || certifiedAnnotationsOnly) throw new Error('请打开未加密的可编辑 PDF 以生成快速 Web 查看副本。');
        const cancel=signal ?? new AbortController().signal;
        return request.view === 'fast-web-options' ? fastWeb.options(cancel) : fastWeb.copy(native.serialize(),cancel);
      }
      if(request.view==='conformance-copy-options' || request.view==='conformance-copy') {
        if(!native||!conformance||protectedPdf||certifiedAnnotationsOnly) throw new Error('请打开未加密的可编辑 PDF 以保存归档副本。');
        const cancel=signal??new AbortController().signal;
        return request.view==='conformance-copy-options'?conformance.options(cancel):conformance.copy(native.serialize(),request.profile,cancel);
      }
      if (request.view === 'contents-plan') {
        signal?.throwIfAborted();
        const [{planPdfContentsPages},{PdfDocumentModel}]=await Promise.all([
          import('./engine/pdfRuntime/editing/pdfContentsPages.js'),import('./engine/pdfRuntime/document/pdfDocumentModel.js'),
        ]);
        if(!(model instanceof PdfDocumentModel)) throw new Error('请在 PDF 编辑模式生成目录。');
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
      if (access && !access.print && request.print === true) throw new Error('当前 PDF 的用户权限不允许打印。');
      if (access && !access.copy && ['text','form-data','annotation-data','scan-export','compare-pdf','compare-pdf-page','page-image','ocr'].includes(String(request.view)))
        throw new Error('当前 PDF 的用户权限不允许复制或导出内容。');
      async function snapshot(window: Record<string, unknown>) {
        const url = ast ? (filePath: string, resource: string) =>
          resourceUrl(filePath, 'pdf-revision:' + ast.revision + ':' + resource) : resourceUrl;
        const result = await document.createPreviewSnapshot(url, window, 0);
        if (certifiedAnnotationsOnly) return { ...result, pdfCertifiedAnnotationsOnly:true };
        if (!access) return signedPdf ? { ...result, pdfReadOnly:'signed' } : result;
        return { ...result, pdfAccess: access,
          ...(native && protectedPdf && !legacyPageReorderOnly ? {pdfWritableProtected:true} : {}),
          ...(legacyPageReorderOnly ? {pdfLegacyPageReorderOnly:true} : {}),
          ...(signedPdf ? {pdfReadOnly:'signed'} : {}),
          ...(!access.copy ? { pages: result.pages.map((page: Record<string, unknown>) => ({ ...page, textItems: [] })) } : {}),
        };
      }
      if (request.view === 'signatures' || request.view === 'signed-revision') {
        signal?.throwIfAborted();
        const [{ inspectPdfSignatures,openPdfSignedRevision }, { PdfDocumentModel, parsePdfDocumentModel }] = await Promise.all([
          import('./engine/pdfRuntime/document/pdfSignatureInspection.js'),
          import('./engine/pdfRuntime/document/pdfDocumentModel.js'),
        ]);
        const documentModel = certifiedAnnotationsOnly && native ? parsePdfDocumentModel(Buffer.from(native.serialize()))
          : model instanceof PdfDocumentModel ? model : signedPdf ?? protectedPdf ?? parsePdfDocumentModel(Buffer.from(source.bytes));
        if (request.view === 'signatures') {
          const report = await inspectPdfSignatures(documentModel,{signal});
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
        return {revision:revision.revision,total,page,width:rendered.width,height:rendered.height,
          image:rendered.canvas.toBuffer('image/png').toString('base64')};
      }
      const compare = request.view === 'compare-pdf' || request.view === 'compare-pdf-page';
      const visibility = !compare && request.layerVisibility && typeof request.layerVisibility === 'object' && !Array.isArray(request.layerVisibility)
        ? request.layerVisibility : undefined;
      const usage = !compare && request.print === true ? 'Print' : !compare && request.baseLayerConfig === true ? 'Default' : 'View';
      const declaredAppearance=request.annotationAppearance===undefined ? undefined : record(request.annotationAppearance,'PDF 批注外观');
      const annotationAppearance=declaredAppearance && typeof declaredAppearance.id==='string' && /^annot:\d+(?::\d+)?$/u.test(declaredAppearance.id)
        && (declaredAppearance.phase==='N' || declaredAppearance.phase==='R' || declaredAppearance.phase==='D') ? declaredAppearance : undefined;
      if (declaredAppearance && !annotationAppearance) throw new TypeError('请选择 PDF 批注及外观状态。');
      const optionsForRead = { ...engineOptions, documentId:source.id, layers: { usage, visibility,
        ...(annotationAppearance ? {annotationAppearance} : {}),
        ...((request.print === true || request.view==='scan-export') && request.printComments === false ? { comments: false } : {}),
        ...((request.print === true || request.view==='scan-export') && request.printForms === false ? { forms:false } : {}) } };
      const readingModel = model ?? signedPdf ?? protectedPdf;
      if (request.view==='alternate-presentation-preview') {
        if (access?.copy===false) throw new Error('当前 PDF 的用户权限不允许导出嵌入媒体。');
        if (typeof request.id!=='string' || !/^alternate-presentation:\d+$/u.test(request.id)) {
          throw new TypeError('请选择有效的 PDF 幻灯片。');
        }
        signal?.throwIfAborted();
        const {parsePdfDocumentModel} = await import('./engine/pdfRuntime/document/pdfDocumentModel.js');
        const svg = readPdfAlternatePresentation(readingModel ?? parsePdfDocumentModel(Buffer.from(source.bytes)), request.id);
        if (!svg) throw new Error('此 PDF 幻灯片没有支持的本地 SVG 首页。');
        return {svg};
      }
      if (request.view==='page-thumbnail') {
        if (access?.copy===false) throw new Error('当前 PDF 的用户权限不允许复制或导出内容。');
        if (typeof request.page!=='number' || !Number.isInteger(request.page) || request.page<1) throw new RangeError('请选择有效的 PDF 页面。');
        signal?.throwIfAborted();
        const [{readPdfAuthoredThumbnail},{parsePdfDocumentModel}]=await Promise.all([
          import('./engine/pdfRuntime/document/pdfCatalogResources.js'),import('./engine/pdfRuntime/document/pdfDocumentModel.js'),
        ]);
        const documentModel=readingModel ?? parsePdfDocumentModel(Buffer.from(source.bytes));
        const picture=readPdfAuthoredThumbnail(documentModel,request.page,engineOptions.environmentBonds);
        if (!picture) throw new Error('此 PDF 页面没有可读取的嵌入缩略图。');
        return {page:request.page,width:picture.width,height:picture.height,image:picture.bytes.toString('base64')};
      }
      if (request.view==='embedded-link') {
        const [{resolvePdfEmbeddedNavigation},{parsePdfDocumentModel}]=await Promise.all([
          import('./engine/pdfRuntime/document/pdfEmbeddedNavigation.js'),import('./engine/pdfRuntime/document/pdfDocumentModel.js'),
        ]);
        if (access?.copy===false) throw new Error('当前 PDF 的用户权限不允许复制或导出内容。');
        const readable=readingModel ?? parsePdfDocumentModel(Buffer.from(source.bytes));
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
        const [{readPdfInitialModelSource},{renderPdfInitialModelView},{PdfDocumentModel,parsePdfDocumentModel}]=await Promise.all([
          import('./engine/pdfRuntime/document/pdfSpecialAnnotationStructure.js'),
          import('./engine/pdfRuntime/model3d/pdfModelPreview.js'),import('./engine/pdfRuntime/document/pdfDocumentModel.js'),
        ]);
        const readable=readingModel instanceof PdfDocumentModel ? readingModel : parsePdfDocumentModel(Buffer.from(source.bytes));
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
          const overlay=pdf.createPdfPreviewDocumentSourceFromModel(source.name,
            pdfModelOverlayDocument(readable,ref,width,height,scale),engineOptions);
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
        const [{readPdfRichMediaViewSnapshot},{encodePdfImageStreamAsPng},{createPdfImageEncodingContext},{parsePdfDocumentModel}]=await Promise.all([
          import('./engine/pdfRuntime/document/pdfRichMediaLegacy.js'),import('./engine/pdfRuntime/image/pdfImageEncoding.js'),
          import('./engine/pdfRuntime/content/pdfStreamContexts.js'),import('./engine/pdfRuntime/document/pdfDocumentModel.js'),
        ]);
        const readable=readingModel ?? parsePdfDocumentModel(Buffer.from(source.bytes));
        const selected=typeof request.annotationId==='string' && typeof request.page==='number' && typeof request.viewRef==='string'
          ? readPdfRichMediaViewSnapshot(readable,request.page,request.annotationId,request.viewRef) : undefined;
        if (!selected) throw new Error('此富媒体视图没有可预览的快照。');
        signal?.throwIfAborted();
        const imageContext=createPdfImageEncodingContext(readable.objects,engineOptions.environmentBonds,selected.resources);
        const encoded=encodePdfImageStreamAsPng(imageContext,selected.image);
        return {name:selected.name,width:selected.width,height:selected.height,image:encoded.toString('base64')};
      }
      if (request.view==='annotation-appearances') {
        const [{inspectPdfAnnotationAppearances},{PdfDocumentModel,parsePdfDocumentModel}]=await Promise.all([
          import('./engine/pdfRuntime/document/pdfAnnotationAppearanceRegistry.js'),import('./engine/pdfRuntime/document/pdfDocumentModel.js'),
        ]);
        const inspected=readingModel instanceof PdfDocumentModel ? readingModel : parsePdfDocumentModel(Buffer.from(source.bytes));
        return inspectPdfAnnotationAppearances(inspected,signal);
      }
      if (request.view==='output-proof-options') {
        return overprint && native && !source.password ? overprint.options(signal ?? new AbortController().signal) : {available:false};
      }
      if (request.view === 'process-screen-proof') {
        if (access?.print === false) throw new Error('当前 PDF 的权限不允许预览打印色版。');
        const [{ processColorant, renderPdfProcessPlate }, { parsePdfDocumentModel }, { createCanvas }] = await Promise.all([
          import('./engine/pdfRuntime/graphics/pdfProcessScreenProof.js'),
          import('./engine/pdfRuntime/document/pdfDocumentModel.js'),
          drawing.context(),
        ]);
        const page = Number(request.page);
        const channel = processColorant(request.colorant);
        const proofModel = readingModel ?? parsePdfDocumentModel(Buffer.from(source.bytes));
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
        const { PdfDocumentModel,parsePdfDocumentModel }=await import('./engine/pdfRuntime/document/pdfDocumentModel.js');
        const proofModel=readingModel instanceof PdfDocumentModel ? readingModel : parsePdfDocumentModel(Buffer.from(source.bytes));
        const page=Number(request.page);
        const total=proofModel.getPages().length;
        if (!Number.isSafeInteger(page) || page<1 || page>total) throw new RangeError('Select a page within the PDF');
        const { profile, bytes, proofSpace } = selectPdfProofProfile(proofModel,page,request.outputIntent,engineOptions.environmentBonds,request.overprint===true);
        if (request.overprint===true) {
          if (!overprint || !native || source.password) throw new Error('此 PDF 当前无法使用已配置的叠印渲染器。');
          const documentBytes=native.serialize();
          const image=await overprint.draw(documentBytes,bytes,page,signal ?? new AbortController().signal);
          const {width,height}=pdfPageViewportSize(proofModel.getPages()[page-1]);
          return {page,total,profile,width,height,overprint:true,image:image.toString('base64')};
        }
        const proofOptions = {
          ...optionsForRead, layers:{ ...optionsForRead.layers, usage:'Print' },
          environmentBonds:{ ...engineOptions.environmentBonds, pdfProofSpace:proofSpace },
        };
        const proof = ast ? pdf.createPdfPreviewDocumentSourceFromAst(source.name, ast, proofOptions)
          : pdf.createPdfPreviewDocumentSourceFromModel(source.name, proofModel, proofOptions);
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
        return inspectSelectedPdfProfile(readingModel, request.profile, signal);
      }
      const document = ast ? pdf.createPdfPreviewDocumentSourceFromAst(source.name, ast, optionsForRead)
        : readingModel ? pdf.createPdfPreviewDocumentSourceFromModel(source.name, readingModel, optionsForRead)
          : pdf.createPdfPreviewDocumentSource(source.name, source.bytes, optionsForRead);
      if (request.view==='page-import-preview') {
        if (!ast || protectedPdf || access?.assemble===false) throw new Error('请打开可编辑的未加密 PDF 以预览插页。');
        if (!Array.isArray(request.sources) || !request.sources.length) throw new Error('请选择来源 PDF。');
        const [{readPdfPageImportSource},{previewPdfDocumentAstCommand},{prepareImportedAcroForm},{extractPdfDocumentStructure}]=await Promise.all([
          import('./engine/pdfRuntime/editing/pdfPageImport.js'),import('./engine/pdfRuntime/editing/pdfDocumentSession.js'),
          import('./engine/pdfRuntime/editing/pdfPageImportForm.js'),import('./engine/pdfRuntime/document/pdfDocumentStructure.js'),
        ]);
        const cancel=signal ?? new AbortController().signal;
        let candidate=ast;
        const summaries=[];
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
          const imported=readPdfPageImportSource(edit.dataBase64);
          const structure=extractPdfDocumentStructure(imported);
          const count=imported.getPages().length;
          const numbers=Array.isArray(edit.pageNumbers) ? edit.pageNumbers as number[] : Array.from({length:count},(_,index)=>index+1);
          const at=Number(edit.replacePage ?? edit.position ?? (candidate.model as PdfDocumentModel).getPages().length+1);
          const renamed=edit.replacePage===undefined && numbers.length===count
            ? prepareImportedAcroForm(candidate.model,imported)?.renamedNames ?? [] : [];
          candidate=previewPdfDocumentAstCommand(candidate,edit);
          const labels=new Map<number,string>(structure.pageLabels.map((label:{pageNumber:number;label:string})=>[label.pageNumber,label.label]));
          const links=numbers.reduce((sum,page)=>sum+(structure.pageAnnotations.get(page) ?? []).filter((item:{subtype?:string;destination?:unknown})=>
            item.subtype==='Link' && item.destination).length,0);
          for (const [index,page] of numbers.entries()) positions.push({source:page,label:labels.get(page) ?? String(page),destination:at+index,file:item.name});
          summaries.push({file:item.name,links,bookmarks:structure.outline.length,tagged:Boolean(structure.logicalStructure?.elements?.length),renamed});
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
      if (request.view === 'page-copy') {
        if (access?.assemble === false || access?.copy === false) throw new Error('当前 PDF 权限不允许抽取页面。');
        if (!ast || protectedPdf) throw new Error('Open an unsigned and unencrypted PDF to extract its native pages');
        const [{ previewPdfDocumentAstCommand }, { compilePdfDocumentAst }] = await Promise.all([
          import('./engine/pdfRuntime/editing/pdfDocumentSession.js'), import('./engine/pdfRuntime/document/pdfDocumentAst.js'),
        ]);
        signal?.throwIfAborted();
        const selected = previewPdfDocumentAstCommand(ast, { kind:'pdf.keepPages', pageNumbers:request.pageNumbers });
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
        if (request.view === 'compare-pdf-page') return capture(request.page);
        if (typeof request.reference !== 'function') throw new Error('Choose a second PDF to compare');
        const [left, right] = await Promise.all([capture(request.leftPage), request.reference() as Promise<CapturedPdfPage>]);
        if (!left.page && !right.page) throw new Error('Choose at least one existing PDF page');
        return comparePdfPages(await drawing.context(), left, right, cancel);
      }
      if (request.view === 'clean-copy-options' || request.view === 'clean-copy') {
        const original = ast ?? signedPdf;
        if (!original) throw new Error('Open an unencrypted PDF to inspect cleanup');
        if (request.view === 'clean-copy-options') return pdfCleanCopyOptions(original);
        signal?.throwIfAborted();
        const { bytes, ...report } = createPdfCleanCopy(original, request);
        return { ...report, size: bytes.length, base64: bytes.toString('base64') };
      }
      if (request.view==='form-data-import-preview') {
        if (!ast || certifiedAnnotationsOnly || access?.form===false) throw new Error('当前 PDF 不允许导入表单数据。');
        signal?.throwIfAborted();
        return previewPdfFormImport(ast.model,request);
      }
      if (request.view==='form-fields-copy') {
        if (!ast || certifiedAnnotationsOnly || protectedPdf || access?.form===false) throw new Error('当前 PDF 不允许生成字段扁平化副本。');
        const selected=request.fieldIds;
        if (!Array.isArray(selected) || !selected.length || selected.length>1000 || !selected.every(item=>typeof item==='string')) {
          throw new TypeError('请选择要在副本中扁平化的字段。');
        }
        signal?.throwIfAborted();
        const [{previewPdfDocumentAstCommand},{compilePdfDocumentAst}]=await Promise.all([
          import('./engine/pdfRuntime/editing/pdfDocumentSession.js'),import('./engine/pdfRuntime/document/pdfDocumentAst.js'),
        ]);
        const draft=previewPdfDocumentAstCommand(ast,{operation:'flattenFields',fieldIds:selected});
        const bytes=compilePdfDocumentAst(draft,{mode:'full'});
        signal?.throwIfAborted();
        return {base64:bytes.toString('base64')};
      }
      // Compare the planned, already sanitized model to a fresh parse of the downloaded file.
      // Only digests and page coordinates leave this process. Object references change on full rewrite.
      async function redactionChecks(model:PdfDocumentModel,ranges:{page:number;polygons:unknown[]}[]) {
        const reader=pdf.createPdfPreviewDocumentSourceFromModel('redaction.pdf',model,engineOptions);
        const digest=(data:unknown)=>createHash('sha256').update(JSON.stringify(data,(_,value)=>
          typeof value==='number' ? Math.round(value*1e5)/1e5 : value)).digest('hex');
        const checks=[];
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
          const entry=preview.pages[0];
          const copy=entry.textItems.map((item:Record<string,unknown>)=>[item.text,item.source,item.x,item.y,item.width,item.height]);
          const paths=entry.renderOps.filter((op:Record<string,unknown>)=>
            /path|moveTo|lineTo|curveTo|fill|stroke|clip|rect/iu.test(String(op.type)))
            .map((op:Record<string,unknown>)=>[op.type,op.x,op.y,op.args,op.path,op.points,op.width,op.height]);
          checks.push({page,regions,remaining,rendered,glyphs:digest(glyphs),copy:digest(copy),
            search:digest(reader.readTextPages(undefined,[page])),images:digest(assets.sort()),paths:digest(paths)});
        }
        return checks;
      }
      if (request.view==='redacted-copy-verification') {
        const digest=request.digest;
        if (typeof digest!=='string' || !/^[0-9a-f]{64}$/u.test(digest)) throw new TypeError('Expected the fingerprint of a generated redacted PDF');
        signal?.throwIfAborted();
        const matches=createHash('sha256').update(source.bytes).digest('hex')===digest;
        if (!matches) return {matches:false};
        const {parsePdfDocumentModel}=await import('./engine/pdfRuntime/document/pdfDocumentModel.js');
        const parsed=parsePdfDocumentModel(Buffer.from(source.bytes));
        const pending=pdfTextRedactionOptions(parsed).marks;
        const result={matches:true,revisions:parsed.xref.revisions.length,pages:parsed.getPages().length,pendingMarks:pending.length};
        const expected=request.checks;
        if (!Array.isArray(expected) || !expected.length || expected.length>250) return {...result,contentMatches:false};
        const ranges=expected.flatMap(entry=>entry.regions);
        if (ranges.length>250 || ranges.some(range=>!Number.isSafeInteger(range.page) || !Array.isArray(range.polygons)
          || !range.polygons.length || range.polygons.some((polygon:unknown)=>!Array.isArray(polygon) || polygon.length!==4
            || polygon.some(point=>!Array.isArray(point) || point.length!==2 || !point.every(Number.isFinite))))) {
          throw new Error('请选择有效的脱敏核验范围。');
        }
        const actual=await redactionChecks(parsed,ranges);
        signal?.throwIfAborted();
        const failed=actual.filter((check,i)=>check.remaining || check.page!==expected[i]?.page
          || (['rendered','glyphs','copy','search','images','paths'] as const).some(key=>check[key]!==expected[i]?.[key]));
        return {...result,contentMatches:actual.length===expected.length && !failed.length,failedPages:failed.map(check=>check.page)};
      }
      if (request.view === 'text-redaction-options' || request.view === 'text-redacted-copy' || request.view === 'content-redacted-copy') {
        if (!ast) throw new Error('Open an unsigned and unencrypted PDF to redact text');
        if (request.view === 'text-redaction-options') return pdfTextRedactionOptions(ast.model);
        signal?.throwIfAborted();
        const canvas = request.view === 'content-redacted-copy' ? await drawing.context() : undefined;
        signal?.throwIfAborted();
        const plan=planPdfContentRedaction(ast,request,engineOptions.environmentBonds,canvas);
        const planned=materializePdfDocumentAst(plan.ast);
        const checks=await redactionChecks(planned,plan.ranges);
        if (checks.some(check=>check.remaining)) throw new Error('部分范围仍有可提取内容，未生成副本。');
        const {bytes}=rewritePdfDocument(planned,plan.filter);
        const report={...plan.report,checks};
        signal?.throwIfAborted();
        return { ...report, digest:createHash('sha256').update(bytes).digest('hex'), size: bytes.length, base64: bytes.toString('base64') };
      }
      if (request.view==='page-decoration-draft' || request.view==='image-replacement-preview') {
        const replacing=request.view==='image-replacement-preview';
        if (!ast || certifiedAnnotationsOnly || legacyPageReorderOnly || access?.modify===false) {
          throw new Error(replacing ? '当前 PDF 不允许替换图片。' : '当前 PDF 不允许预览页面装饰。');
        }
        const edit=record(request.edit,replacing ? 'PDF 图片替换' : 'PDF 页面装饰');
        const page=request.page;
        const allowed=replacing ? ['replaceImageOccurrence'] : ['appendText','setPageBackground','addImageWatermark'];
        if (typeof page!=='number' || !Number.isSafeInteger(page) || page<1 || page>document.document.pages.length
          || !allowed.includes(String(edit.operation))) {
          throw new RangeError(replacing ? 'PDF 图片替换范围无效。' : 'PDF 页面装饰预览范围无效。');
        }
        const {previewPdfDocumentAstCommand}=await import('./engine/pdfRuntime/editing/pdfDocumentSession.js');
        const cancel=signal ?? new AbortController().signal;
        cancel.throwIfAborted();
        const staged=previewPdfDocumentAstCommand(ast,{...edit,pageNumber:page,lastPage:page});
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
        if (!ast || certifiedAnnotationsOnly || legacyPageReorderOnly || access?.modify === false || access?.copy === false) {
          throw new Error('当前 PDF 不允许预览正文编辑。');
        }
        const edit = request.edit as Record<string, unknown> | undefined;
        const page = edit?.pageNumber;
        if (!edit || typeof page !== 'number' || !Number.isSafeInteger(page) || page < 1 || page > document.document.pages.length) {
          throw new Error('请在当前 PDF 修订中重新选择可编辑的原生文字。');
        }
        const batch = edit.operation === 'batch';
        const ranges = batch ? edit.edits : [edit];
        if (!Array.isArray(ranges) || !ranges.length || ranges.length > 1000) throw new RangeError('PDF 文字预览的范围无效。');
        const edits = ranges.map((range: Record<string, unknown> | undefined) => {
          const target = range?.target as Record<string, unknown> | undefined;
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
          if (!range || (operation !== 'replaceText' && (batch || operation !== 'setTextBlockGeometry'))
            || typeof range.text !== 'string' || range.pageNumber !== page || typeof target?.nodeId !== 'string'
            || target.documentId !== ast.documentId || target.revision !== ast.revision) {
            throw new Error('请在当前 PDF 修订中重新选择可编辑的原生文字。');
          }
          return { operation, pageNumber: page, target, text: range.text, runTexts:range.runTexts };
        });
        const { previewPdfDocumentAstCommand } = await import('./engine/pdfRuntime/editing/pdfDocumentSession.js');
        signal?.throwIfAborted();
        const staged = previewPdfDocumentAstCommand(ast, batch ? { operation: 'batch', edits } : edits[0]);
        const projection = pdf.createPdfPreviewDocumentSourceFromAst(source.name, staged, optionsForRead);
        const url = (filePath: string, resource: string) =>
          resourceUrl(filePath, 'pdf-revision:' + ast.revision + ':' + resource);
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
        const {dpi,turn=0,crop=[0,0,0,0]}=request;
        if (request.mode!=='page' || dpi===undefined) return exportScanImages(document,request,raster,cancel);
        if (typeof dpi!=='number' || !Number.isSafeInteger(dpi) || dpi<36 || dpi>600 || typeof turn!=='number'
          || ![0,90,180,270].includes(turn) || !Array.isArray(crop) || crop.length!==4
          || crop.some(value=>!Number.isFinite(value) || value<0 || value>14400)) throw new RangeError('请检查分辨率、裁剪范围和旋转角度。');
        const scale=dpi/72;
        return exportScanImages(document,request,raster,cancel,async page=>{
          const preview=await document.createPreviewSnapshot(resourceUrl,{pageOffset:page-1,pageLimit:1},0);
          const selected=preview.pages[0];
          const w=Math.ceil(selected.width*scale),h=Math.ceil(selected.height*scale);
          if (w*h>48_000_000 || Math.max(w,h)>16000) throw new RangeError('页面像素过多，请降低导出分辨率。');
          const [left=0,top=0,right=0,bottom=0]=crop.map(value=>Math.round(value*scale));
          const width=w-left-right,height=h-top-bottom;
          if (width<1 || height<1) throw new RangeError('裁剪超出了页面边界。');
          const {canvas,createCanvas}=await raster(preview,async id=>{
            const image=await document.readImageResourceBuffer(id);
            return {mimeType:image.mimeType,bytes:image.buffer};
          },cancel,16000,scale,true);
          const output=createCanvas(turn%180 ? height : width,turn%180 ? width : height);
          const ctx=output.getContext('2d');
          ctx.fillStyle='#fff';
          ctx.fillRect(0,0,output.width,output.height);
          ctx.translate(output.width/2,output.height/2);
          ctx.rotate(turn*Math.PI/180);
          ctx.drawImage(canvas,left,top,width,height,-width/2,-height/2,width,height);
          cancel.throwIfAborted();
          return pdfPngDensity(output.toBuffer('image/png'),dpi);
        });
      }
      if (request.view === 'search' || request.view === 'search-matches') {
        const unreadable: number[] = [];
        const search = request.view === 'search-matches' ? { truncated:false, signal } : undefined;
        const matches = typeof request.query === 'string' && request.query.trim()
          ? document.readTextPages(request.query, undefined, unreadable,search) : [];
        return { matches: access && !access.copy ? matches.map((match: { page:number; source?:string; range?:number[] }) =>
            ({ page:match.page,source:match.source,...(search ? { range:match.range } : {}) })) : matches,
          ...(search?.truncated ? { truncated:true } : {}),
          ...(unreadable.length ? { unreadable } : {}) };
      }
      if (request.view === 'text-block-layout' || request.view === 'text-style-source' || request.view==='text-font-replacement') {
        const {PdfDocumentModel}=await import('./engine/pdfRuntime/document/pdfDocumentModel.js');
        const {planPdfTextStyle}=await import('./engine/pdfRuntime/editing/pdfTextStyleEditing.js');
        if (!(model instanceof PdfDocumentModel)) throw new Error('请以编辑模式打开 PDF 以预览文字排版。');
        signal?.throwIfAborted();
        const command = (request.edit ?? request.command) as Parameters<typeof planPdfTextStyle>[1];
        if (request.view==='text-font-replacement') {
          if (!ast || certifiedAnnotationsOnly || legacyPageReorderOnly || access?.modify===false || access?.copy===false) {
            throw new Error('当前 PDF 不允许预览替代字体。');
          }
          const { resolvePdfEditorSelection }=await import('./engine/pdfRuntime/editing/pdfDocumentEditor.js');
          const resolved=resolvePdfEditorSelection(ast,{...command,operation:'replaceTextWithFont'});
          return planPdfTextStyle(model,resolved,'replacement').replacement;
        }
        return request.view === 'text-block-layout'
          ? planPdfTextStyle(model,{...command,kind:'pdf.reflowTextBlock'},'layout').layout
          : planPdfTextStyle(model,{...command,kind:'pdf.setTextStyle'},'style').captured;
      }
      if (request.view === 'text') return { pages: document.readTextPages(undefined, request.pageNumbers) };
      if (request.view === 'form-data') return { xfdf: document.readFormData() };
      if (request.view === 'annotation-data') return { xfdf: document.readAnnotationData({
        pageNumbers: request.pageNumbers, annotationIds: request.annotationIds,
      }) };
      if (request.view==='annotation-import-preview') {
        if (!ast || access?.annotate===false) throw new Error('当前 PDF 不允许导入批注。');
        const {previewPdfAnnotationImport}=await import('./engine/pdfRuntime/editing/pdfAnnotationInterchange.js');
        signal?.throwIfAborted();
        return previewPdfAnnotationImport(ast.model,request);
      }
      const page = request.page;
      const options = typeof page === 'number' ? {
        pageOffset: Math.max(0, page - 1), pageLimit: 1,
        ...(request.textHitGeometry === true && (!access || native) ? { textHitGeometry:true } : {}),
      } : {};
      if (request.view === 'ocr-block-prepare') {
        if (!model) throw new Error('Open the PDF in edit mode to write recognized text');
        if (request.blockRef !== undefined) {
          const command = { kind: 'pdf.editOcrBlock', pageNumber: page, blockRef: request.blockRef, text: request.text };
          const plan = planPdfOcrBlockEdit(model, command);
          const prepared = { ...command, glyphs: editableOcrGlyphs(plan.runs.map(run => run.text), engineOptions.environmentBonds) };
          return { command: prepared, edit: pdfEditorIntent(prepared) };
        }
        type Run = { text: string; rect: number[]; confidence: number };
        const plan = planPdfOcrLayers(model, request) as { pageNumber: number; region?: number[]; runs: Run[] }[];
        const glyphs = editableOcrGlyphs(plan.flatMap(({ runs }) => runs.map(run => run.text)), engineOptions.environmentBonds);
        const cancel = signal ?? new AbortController().signal;
        const pages = [];
        for (const { pageNumber, region, runs } of plan) {
          cancel.throwIfAborted();
          const snapshot = await document.createPreviewSnapshot(resourceUrl, { pageOffset: pageNumber - 1, pageLimit: 1 }, 0);
          const { canvas, width, height } = await raster(snapshot, async id => {
            const image = await document.readImageResourceBuffer(id);
            return { mimeType: image.mimeType, bytes: image.buffer };
          }, cancel, 1700, 2, true);
          const image = canvas.getContext('2d').getImageData(0, 0, canvas.width, canvas.height);
          pages.push({ pageNumber, region, runs: runs.map(run => ({ ...run, ...editableOcrColors(image, run.rect, width, height) })) });
        }
        const prepared = { kind: 'pdf.writeOcrEditableBlocks', pages, glyphs };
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
        const {native,existing,images}=pdfOcrCoverage(rendered.page);
        let crop = canvas;
        let region: [number, number, number, number] = [0, 0, width, height];
        if (request.region !== undefined) {
          if (!Array.isArray(request.region) || request.region.length !== 4 || !request.region.every(Number.isFinite)
            || request.region[2] <= request.region[0] || request.region[3] <= request.region[1]) throw new TypeError('Select a PDF image region');
          const [left, lower, upperX, upperY] = transformPdfOcrBox(request.region, pdfPageUserSpaceTransform(rendered.page)) as [number, number, number, number];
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
        const recognized=await ocr.recognize(crop.toBuffer('image/png'),request.languages ?? [],region,cancel,native.length>0);
        const {runs,skippedNative}=removeRecognizedNativeText(recognized,native);
        return {pageNumber:page,...(request.region===undefined ? {} : {region}),runs,
          coverage:{native:native.length,existing,images,skippedNative}};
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
      const ast = native?.ast?.() as PdfAst | undefined;
      const model = ast?.model as PdfDocumentModel | undefined;
      const tagged = /^pdf-revision:(\d+):(.+)$/u.exec(resource);
      if (tagged) {
        if (Number(tagged[1]) !== ast?.revision) throw new Error('PDF 画面资源已过期，请刷新页面。');
        resource = tagged[2]!;
      }
      const protectedPdf = model?.security.encrypted ? model : protectedModels.get(source);
      if (resource.startsWith('attachment-thumbnail:') || resource.startsWith('collection-folder-thumbnail:')) {
        if (protectedPdf && !summarizePdfAccess(protectedPdf)?.copy) throw new Error('当前 PDF 的用户权限不允许预览附件。');
        const { parsePdfDocumentModel } = await import('./engine/pdfRuntime/document/pdfDocumentModel.js');
        const readable = model ?? protectedPdf ?? signedModels.get(source) ?? parsePdfDocumentModel(Buffer.from(source.bytes));
        const readThumbnail = resource.startsWith('attachment-thumbnail:') ? readPdfAttachmentThumbnail : readPdfCollectionFolderThumbnail;
        const thumbnail = readThumbnail(readable,resource,engineOptions.environmentBonds);
        return thumbnail ? { bytes: thumbnail.bytes, mimeType:'image/png' } : undefined;
      }
      if (resource.startsWith('embedded-media:')) {
        if (protectedPdf && !summarizePdfAccess(protectedPdf)?.copy) throw new Error('当前 PDF 的用户权限不允许导出嵌入媒体。');
        const readable=protectedPdf ?? signedModels.get(source);
        return readable ? readPdfEmbeddedMediaResource(readable,resource) : native?.readPreviewResource?.(resource);
      }
      if (resource.startsWith('embedded-file:') || resource.startsWith('file-attachment:')) {
        if (protectedPdf) {
          if (!summarizePdfAccess(protectedPdf)?.copy) throw new Error('当前 PDF 的用户权限不允许导出附件。');
          return readPdfAttachmentResource(protectedPdf, resource, source.name);
        }
        return native?.readPreviewResource?.(resource);
      }
      const pdf = await import('./engine/pdfRuntime/pdfEngine.js');
      const readOnlyModel = protectedPdf ?? signedModels.get(source);
      const reader = ast ? pdf.createPdfPreviewDocumentSourceFromAst(source.name, ast, engineOptions)
        : readOnlyModel ? pdf.createPdfPreviewDocumentSourceFromModel(source.name, readOnlyModel, engineOptions)
          : pdf.createPdfPreviewDocumentSource(source.name, source.bytes, engineOptions);
      const image = await reader.readImageResourceBuffer(resource);
      return image ? { bytes: image.buffer, mimeType: image.mimeType } : undefined;
    },
    async render(_page, projected, asset, signal) {
      const { canvas } = await raster(record(await projected()), asset, signal, 1400, 2);
      return { bytes: canvas.toBuffer('image/png'), mimeType: 'image/png' };
    },
  }), {
    async rasterPrintedPdf(bytes: Uint8Array, plan: readonly import('@mokrew/contracts/document-engine').PrintedPage[], signal: AbortSignal) {
      if (!plan.length || plan.length > 40) throw new RangeError('Choose up to 40 printed pages.');
      const { createPdfPreviewDocumentSource } = await import('./engine/pdfRuntime/pdfEngine.js');
      const source = createPdfPreviewDocumentSource('Word printed pages.pdf', bytes, engineOptions);
      if (source.document.pages.length !== plan.length) throw new Error('The print page layout changed.');
      const results = [];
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
