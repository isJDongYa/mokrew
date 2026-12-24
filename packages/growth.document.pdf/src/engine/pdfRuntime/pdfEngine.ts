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
import { pdfPageAt } from '@mokrew/document/pdf/document/pdfPageTree';
import type { PdfEnvironment } from './pdfTypes.js';
import type {
  ParsedPdfDocument, ParsedPdfPage, PdfDocumentSnapshot, PdfFontResourceBuffer,
  PdfGlyphResourceRegistry, PdfImageResourceBuffer, PdfPageModel, PdfPreviewDocumentSource,
  ReadPdfOptions,
} from './pdfTypes.js';
import type { PdfRefValue, PdfStreamValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './document/pdfDocumentModel.js';
import { interpretPdfPage } from './content/pdfPageInterpreter.js';
import { createPdfOptionalContentVisibilityContext } from './content/pdfOptionalContentVisibility.js';
import { readPdfPageDecorations } from './editing/pdfPageDecorations.js';
import { readPdfPageMeasurements } from './document/pdfAnnotationMeasurement.js';
import { createPdfGlyphResourceRegistry } from './content/pdfGlyphResourceRegistry.js';
import { createPdfImageEncodingContext, decodePdfStream, } from './content/pdfStreamContexts.js';
import { createParsedPdfDocumentFromModel } from './document/pdfParsedDocument.js';
import { type PdfDocumentAst, assertPdfDocumentAst, createPdfDocumentAst, parsePdfDocumentAst, readPdfDocumentContentStreamAst } from './document/pdfDocumentAst.js';
import { normalizePdfPageLimit, normalizePdfPageOffset, selectPdfPageWindow, } from './document/pdfPageSelection.js';
import { classifyPdfPage, composePdfPageText, searchPdfPageText } from './document/pdfPageSnapshot.js';
import { mergePdfPreviewTextItems } from './display/pdfPreviewTextLayer.js';
import { parsePdfFontResourceId, parsePdfImageResourceId, parsePdfInlineImageResourceId, } from './document/pdfResourceIds.js';
import { encodePdfImageStreamAsPng, pdfImageMimeType, } from './image/pdfImageEncoding.js';
import { pdfPageViewportSize as pageSize, } from './geometry/pdfPageGeometry.js';
import { createPdfFontDefinition, pdfFontDescriptorForFont, pdfFontFileStreamForDescriptor, } from './font/pdfFontDefinition.js';
import { buildOpenTypeFromCff } from './font/pdfCffOpentype.js';
import { createPdfPreviewSnapshotFromDocumentSnapshot } from './display/pdfPreviewSnapshot.js';
import { pdfDictFromValue as dictFromValue, pdfDictValue as dictValue, pdfNameValue as nameValue, pdfStreamFromValue as streamFromValue, resolvePdfValue as resolveValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef, objectKey, } from '@mokrew/document/pdf/syntax/pdfValues';
import { extractPdfPagePresentation } from './document/pdfPresentationStructure.js';
import { serializePdfXfdfFields } from './document/pdfXfdf.js';
import { pdfPageMarkedContent } from './document/pdfLogicalStructure.js';
import { exportPdfAnnotations } from './editing/pdfAnnotationInterchange.js';
import { orderPdfPageText } from './document/pdfReadingOrder.js';
import { canonicalPdfStreamFilterName } from './filters/pdfFilters.js';
import { summarizePdfAccess } from './document/pdfDocumentAccess.js';
import { resolvePdfStreamStorage } from './filters/pdfEmbeddedStreamData.js';
import { projectPdfTextBlocks } from './editing/pdfTextBlockGeometry.js';
export function createPdfRenderDocument(ast: PdfDocumentAst, canonicalEditTargets = false) {
    assertPdfDocumentAst(ast);
    const { model, documentId, revision } = ast;
    return {
        ...createParsedPdfDocumentFromModel(model),
        model,
        astRevision: Object.freeze({ documentId, revision }),
        canonicalEditTargets,
        astPages: ast.pages,
        readContentStreamAst: (stream: PdfStreamValue, ref: PdfRefValue | undefined, compatibilityDepth: number) =>
            readPdfDocumentContentStreamAst(model, stream, { ...(ref !== undefined && { ref }), compatibilityDepth }),
    };
}

type RenderDocument=ReturnType<typeof createPdfRenderDocument>;

function createDocumentSnapshot(filePath: string, document: RenderDocument, options: ReadPdfOptions = {}, glyphResources: PdfGlyphResourceRegistry = createPdfGlyphResourceRegistry()): PdfDocumentSnapshot {
    const pageOffset = normalizePdfPageOffset(options.pageOffset);
    const pageLimit = normalizePdfPageLimit(options.pageLimit);
    const pageSelection = (page: PdfPageModel) => {
        const nodeId = document.astPages[page.pageNumber - 1]?.meta?.nodeId;
        return nodeId ? { ...document.astRevision, nodeId } : undefined;
    };
    // A print viewport is a projection. The original AST, including an
    // inherited CropBox, must remain unchanged in the live reader.
    const printBox=options.printBox;
    const project=(page: ParsedPdfPage)=>{
        if(!printBox || printBox==='cropBox' || page.pageNumber<=pageOffset
           || (pageLimit!==undefined && page.pageNumber>pageOffset+pageLimit)) return page;
        const rect=page[printBox];
        if(!['mediaBox','bleedBox','trimBox','artBox'].includes(printBox) || options.layers?.usage!=='Print' ||
            !isList(rect) || rect.length!==4 || !rect.every(Number.isFinite)
            || itemAt(rect, 0)>=itemAt(rect, 2) || itemAt(rect, 1)>=itemAt(rect, 3)) throw new Error('无效的 PDF 打印区域');
        return {...page,cropBox:rect};
    };
    const pageSizes = document.pages.map((original) => {
        const page=project(original);
        const astSelection = pageSelection(page);
        const size = pageSize(page);
        const presentation = extractPdfPagePresentation(document.model, page.dict, document.structure.namedDestinations,
            page.inheritance.ancestors, document.version ?? undefined);
        return {
            pageNumber: page.pageNumber,
            width: size.width,
            height: size.height,
            rotation: page.rotation,
            mediaBox: [...page.mediaBox],
            cropBox: [...page.cropBox],
            bleedBox: [...page.bleedBox],
            trimBox: [...page.trimBox],
            artBox: [...page.artBox],
            userUnit: page.userUnit,
            ...(presentation ? { presentation } : {}),
            ...(astSelection ? { astSelection } : {}),
        };
    });
    const pages = selectPdfPageWindow(document.pages, pageOffset, pageLimit).map((original) => {
        const page=project(original);
        const astSelection = pageSelection(page);
        const blockRuns: Parameters<typeof projectPdfTextBlocks>[2] | undefined = (options.textHitGeometry || options.textGeometry==='layout') && document.canonicalEditTargets ? [] : undefined;
        const interpretation = interpretPdfPage(
            filePath,
            options.slideObjects ? {...document,slideObjects:true} : document,
            page,
            glyphResources,
            options.environmentBonds,
            options.layers,
            options.textHitGeometry ? 'hit' : options.textGeometry,
            undefined,
            blockRuns && (run => blockRuns.push(run)),
        );
        if (interpretation.unreadableContent) throw new Error(interpretation.unreadableContent);
        const size = pageSize(page);
        const reading=orderPdfPageText(page,interpretation.textItems,document.structure.logicalStructure,interpretation.operations);
        const text = composePdfPageText(reading.items);
        // Logical reading excludes pagination artifacts. Keep an independent
        // display projection for selecting the authored stationery on paper.
        const artifacts=interpretation.textItems.filter(item=>item.semanticTag?.artifact);
        const owned=artifacts.length?readPdfPageDecorations(document.model,page):[];
        const groups=new Map(owned.map(item=>[item.ref.join(':'),item.decoration]));
        const stationery=artifacts.flatMap(item=>{
            const streamKey=item.contentSource?.streamReference?.join(':');
            const decoration=streamKey ? groups.get(streamKey) : undefined;
            if(!decoration)return [];
            const {editTarget,...shown}=item;
            return [{...shown,decoration,nativeEditRestriction:'page-decoration'}];
        });
        const measurements=readPdfPageMeasurements(document,page.dict);
        const records = blockRuns ? projectPdfTextBlocks(document.model,page,blockRuns,document.astRevision) : [];
        const textBlockKey = (nodeId: string, operand: number) => nodeId + ':' + operand;
        const textBlockIds = new Map(records.flatMap(block => block.members.map(member =>
            [textBlockKey(member.nodeId,member.operand), { id:block.id,...('start' in member ? {start:member.start,end:member.end} : {}) }])));
        const textItems = records.length ? reading.items.map((item) => {
            const target = item.editTarget;
            const member = target?.nodeId && textBlockIds.get(textBlockKey(target.nodeId,target.textOperandIndex));
            return member ? { ...item, textBlockId:member.id, textBlockStart:member.start, textBlockEnd:member.end } : item;
        }) : reading.items;
        return {
            pageNumber: page.pageNumber,
            width: size.width,
            height: size.height,
            rotation: page.rotation,
            mediaBox: [...page.mediaBox],
            cropBox: [...page.cropBox],
            bleedBox: [...page.bleedBox],
            trimBox: [...page.trimBox],
            artBox: [...page.artBox],
            userUnit: page.userUnit,
            inheritance: page.inheritance,
            ...(astSelection ? { astSelection } : {}),
            text,
            textItems:stationery.length?[...textItems,...stationery]:textItems,
            ...(blockRuns ? { textBlocks:records.map(({members,...block}) => block) } : {}),
            readingOrder: reading.readingOrder,
            images: interpretation.images,
            annotations: (document.structure.pageAnnotations.get(page.pageNumber) ?? []).filter(({ id }) => !interpretation.hiddenAnnotations?.has(id)),
            ...(measurements.length ? {measurements} : {}),
            fonts: interpretation.fonts,
            imageCount: interpretation.images.length,
            hasText: text.length > 0,
            hasImages: interpretation.images.length > 0,
            pageKind: classifyPdfPage(text.length > 0, interpretation.images.length),
            colorTarget:{space:'sRGB',usage:options.layers?.usage==='Print'?'Print':'View',
                ...optionalField('simulation', options.environmentBonds?.pdfProofSpace?.alternate.kind)},
            diagnostics: interpretation.diagnostics,
            renderResources: interpretation.renderResources,
            renderOps: interpretation.renderOps,
            operations: interpretation.operations,
            ...(interpretation.pathHits ? {pathHits:interpretation.pathHits} : {}),
            ...(interpretation.formHits ? {formHits:interpretation.formHits} : {}),
            markedContent: pdfPageMarkedContent(page, interpretation.operations, document.structure.logicalStructure,document.model),
        };
    });
    return {
        format: 'pdf',
        parser: 'native',
        filePath,
        version: document.version,
        astRevision: document.astRevision,
        pageCount: document.pages.length,
        pageOffset,
        pageLimit,
        pageSizes,
        metadata: {
            PDFFormatVersion: document.version,
            objectCount: document.objects.size,
            pdfCapabilities: document.capabilities,
            objectSourceCount: document.structure.objectIndex.sources.length,
            objectReferenceCount: document.structure.objectIndex.references.length,
            streamFilterObjectCount: document.structure.streamFilters.length,
            formFieldCount: document.structure.formFields.length,
            attachmentCount: document.structure.attachments.length,
            fontResourceCount: document.structure.fonts.length,
            outputIntentCount: document.structure.outputIntents.length,
            nameTreeCount: document.structure.nameTrees.length,
            optionalContentGroupCount: document.structure.optionalContent?.groups.length ?? 0,
            encrypted: document.security.encrypted,
        },
        objectIndex: document.structure.objectIndex,
        syntax: document.structure.syntax,
        streamFilters: document.structure.streamFilters,
        ...optionalField('namedDestinations', document.structure.namedDestinations),
        outline: document.structure.outline,
        ...optionalField('pageLabelRanges', document.structure.pageLabelRanges),
        pageLabels: document.structure.pageLabels,
        attachments: document.structure.attachments,
        formFields: document.structure.formFields,
        pageLinks: [...document.structure.pageAnnotations.values()].flatMap(items => items.flatMap(item =>
            item.subtype === 'Link' && item.destination?.pageNumber
                ? [{ ...optionalField('from', item.pageNumber), to: item.destination.pageNumber }] : [])),
        annotationIndex: [...document.structure.pageAnnotations.values()].flat().filter(item =>
            !['Widget', 'Popup', 'Link'].includes(item.subtype) && (item.screenVisible!==false && !((item.flags??0) & (2 | 32))
                || item.inReplyToRef && item.stateModel === 'Review')),
        ...optionalField('annotationTabOrders', document.structure.annotationTabOrders),
        ...optionalField('acroForm', document.structure.acroForm),
        fontResources: document.structure.fonts,
        ...optionalField('documentMetadata', document.structure.metadata),
        ...optionalField('documentLanguage', document.structure.documentLanguage),
        ...optionalField('profileDeclarations', document.structure.profileDeclarations),
        ...optionalField('profileChecks', document.structure.profileChecks),
        ...optionalField('objectMetadata', document.structure.objectMetadata),
        ...optionalField('documentParts', document.structure.documentParts),
        ...optionalField('catalogResources', document.structure.catalogResources),
        documentInfo: document.structure.documentInfo,
        outputIntents: document.structure.outputIntents,
        nameTrees: document.structure.nameTrees,
        ...optionalField('optionalContent', document.structure.optionalContent),
        ...(document.structure.optionalContent ? {
            layerVisibility: createPdfOptionalContentVisibilityContext(document, options.layers).groupVisibility(),
        } : {}),
        ...optionalField('logicalStructure', document.structure.logicalStructure),
        ...optionalField('viewerPreferences', document.structure.viewerPreferences),
        openDestination: document.structure.openDestination,
        ...optionalField('openAction', document.structure.openAction),
        additionalActions: document.structure.additionalActions,
        security: document.security,
        pages,
    };
}
export async function readPdfDocumentBuffer(filePath: string, buffer: Buffer, options: ReadPdfOptions = {}): Promise<PdfDocumentSnapshot> {
    const ast = parsePdfDocumentAst(buffer, { ...options, repairPageTree: false });
    return createDocumentSnapshot(filePath, createPdfRenderDocument(ast), options);
}
export async function readPdfDocumentModel(filePath: string, model: PdfDocumentModel, options: ReadPdfOptions & {documentId?:string} = {}) {
    const ast = createPdfDocumentAst(model, { ...optionalField('documentId', options.documentId), repairPageTree:false });
    return createDocumentSnapshot(filePath, createPdfRenderDocument(ast), options);
}
// Only completed buffers count towards the byte limit. A pending request is
// shared, and discarding its cache entry never invalidates the caller's result.
type ImageCache=WeakMap<PdfStreamValue, WeakRef<Buffer>>;
class PdfResourceCache<T extends PdfFontResourceBuffer | PdfImageResourceBuffer> {
    readonly capacity: number;
    readonly byteLimit: number;
    readonly entries = new Map<string,{bytes:number;pending:Promise<T>}>();
    bytes = 0;
    evictions = 0;
    constructor(capacity: number,byteLimit: number) {
        this.capacity=capacity;
        this.byteLimit=byteLimit;
    }
    trim() {
        while (this.entries.size>this.capacity || this.bytes>this.byteLimit) {
            const oldest=this.entries.entries().next();
            if(oldest.done)break;
            const [key,entry]=oldest.value;
            this.bytes-=entry.bytes;
            this.entries.delete(key);
            this.evictions++;
        }
    }
    read(key: string,load: ()=>T,stage: 'font'|'image') {
        const prior=this.entries.get(key);
        if (prior) {
            this.entries.delete(key);
            this.entries.set(key,prior);
            return prior.pending;
        }
        const entry={bytes:0,pending:Promise.resolve().then(load).catch((cause:unknown)=>{
            if(cause && typeof cause==='object' && (
                ('name' in cause && cause.name==='AbortError') || ('code' in cause && cause.code==='PDF_PARSE_LIMIT'))) throw cause;
            const message=cause && typeof cause==='object' && 'message' in cause ? String(cause.message ?? '') : '';
            const label=stage==='font'?'字体':'图像';
            throw Object.assign(new Error('PDF '+label+'资源 '+key+' 读取失败。其他资源可继续读取。'+message,{cause}),
                {code:'PDF_RESOURCE_DECODE',stage,resourceId:key,recovery:'retry-resource'});
        })};
        this.entries.set(key,entry);
        this.trim();
        void entry.pending.then(result=>{
            if (this.entries.get(key)!==entry) return;
            entry.bytes=result.buffer.byteLength;
            this.bytes+=entry.bytes;
            this.trim();
        },()=>{
            if (this.entries.get(key)===entry) this.entries.delete(key);
        });
        return entry.pending;
    }
    usage() {
        return {entries:this.entries.size,bytes:this.bytes,evictions:this.evictions,
            maxEntries:this.capacity,maxBytes:this.byteLimit};
    }
    clear() {
        this.entries.clear();
        this.bytes=0;
    }
}
class ParsedPdfPreviewDocumentSource {
    filePath: string;
    document: RenderDocument;
    options:ReadPdfOptions;
    glyphResources = createPdfGlyphResourceRegistry();
    fontResources = new PdfResourceCache<PdfFontResourceBuffer>(32,32*1024*1024);
    imageResources = new PdfResourceCache<PdfImageResourceBuffer>(8,64*1024*1024);
    sharedImages:ImageCache = new WeakMap<PdfStreamValue, WeakRef<Buffer>>();
    resourceUsage() {
        return {fonts:this.fontResources.usage(),images:this.imageResources.usage(),glyphs:this.glyphResources.version};
    }
    clearResources() {
        this.fontResources.clear();
        this.imageResources.clear();
        this.sharedImages = new WeakMap<PdfStreamValue, WeakRef<Buffer>>();
        this.glyphResources=createPdfGlyphResourceRegistry();
    }
    constructor(filePath: string, document: RenderDocument, options: ReadPdfOptions) {
        this.filePath = filePath;
        this.document = document;
        this.options = options;
    }
    async createPreviewSnapshot(imageUrlBuilder: (filePath: string, resourceId: string) => string, options: ReadPdfOptions = {}, renderResourceVersion = 0) {
        const viewOptions = { ...this.options, ...options };
        const snapshot = createDocumentSnapshot(this.filePath, this.document, viewOptions, this.glyphResources);
        return createPdfPreviewSnapshotFromDocumentSnapshot(snapshot, this.filePath, imageUrlBuilder, this.glyphResources.snapshotSince(renderResourceVersion), viewOptions);
    }
    comparisonSnapshot(page: number, imageUrlBuilder: (_path: string, id: string) => string) {
        const options = { ...this.options, pageOffset: page - 1, pageLimit: 1, textGeometry: true };
        const snapshot = createDocumentSnapshot(this.filePath, this.document, options, this.glyphResources);
        return {
            preview: createPdfPreviewSnapshotFromDocumentSnapshot(snapshot, this.filePath, imageUrlBuilder, this.glyphResources.snapshotSince(0), options),
            runs: snapshot.pages[0]?.textItems ?? [],
        };
    }
    readTextPages(query?: string, pageNumbers?: unknown, unreadable?: number[], search?: { truncated:boolean; signal?:AbortSignal; remaining?:number; matchCase?:boolean; wholeWord?:boolean }) {
        const validSelection=(input:unknown):input is number[]=>isList(input) && input.length>0
            && input.every(page=>typeof page==='number' && Number.isSafeInteger(page) && page>=1 && page<=this.document.pages.length);
        if (pageNumbers !== undefined && !validSelection(pageNumbers)) {
            throw new RangeError('PDF text export requires a valid page selection');
        }
        const selected = pageNumbers === undefined ? this.document.pages :
            [...new Set(pageNumbers)].sort((a,b)=>a-b).map(n=>pdfPageAt(this.document.pages,n));
        const terms = typeof query === 'string' ? query.toLocaleLowerCase() : undefined;
        const source = search && query?.trim() ? query.trim().split(/\s+/u)
            .map(term=>term.replace(/[.*+?^${}()|[\]\\]/gu,'\\$&')).join('\\s+') : undefined;
        const pattern = source ? new RegExp(search?.wholeWord
            ? '(?<![\\p{L}\\p{N}\\p{M}_])'+source+'(?![\\p{L}\\p{N}\\p{M}_])' : source,search?.matchCase ? 'gu' : 'giu') : undefined;
        const text: ({page:number; text:string; source?:'mixed'|'ocr'} | ({ page:number } & ReturnType<typeof searchPdfPageText>['hits'][number]))[] = [];
        for (const page of selected) {
            search?.signal?.throwIfAborted();
            let interpreted: ReturnType<typeof interpretPdfPage>;
            try {
                interpreted = interpretPdfPage(this.filePath, this.document, page, this.glyphResources, this.options.environmentBonds, this.options.layers);
                if (interpreted.unreadableContent) throw new Error(interpreted.unreadableContent);
            } catch (error) {
                if (!unreadable) throw error;
                unreadable.push(page.pageNumber);
                continue;
            }
            const reading=orderPdfPageText(page,interpreted.textItems,this.document.structure.logicalStructure,interpreted.operations);
            if (pattern && search) {
                const {hits,truncated}=searchPdfPageText(mergePdfPreviewTextItems(reading.items),pattern,(search.remaining??10000)-text.length);
                text.push(...hits.map(hit=>({page:page.pageNumber,...hit})));
                search.truncated=truncated;
                if (truncated) break;
                continue;
            }
            const value = composePdfPageText(reading.items);
            if (terms === undefined) { text.push({ page: page.pageNumber, text: value }); continue; }
            if (!value.toLocaleLowerCase().includes(terms)) continue;
            const ocr = interpreted.textItems.filter(item => item.source === 'ocr');
            const fromOcr = ocr.length && composePdfPageText(ocr).toLocaleLowerCase().includes(terms);
            const fromNative = !fromOcr || composePdfPageText(reading.items.filter((item) => item.source !== 'ocr')).toLocaleLowerCase().includes(terms);
            text.push({ page: page.pageNumber, text: value, ...(fromOcr ? { source: fromNative ? 'mixed' : 'ocr' } : {}) });
        }
        return text;
    }
    readFormData() {
        return serializePdfXfdfFields(this.document.structure.formFields,this.document.model);
    }
    readAnnotationData(selection: import('./editing/pdfAnnotationInterchange.js').AnnotationExport) {
        return exportPdfAnnotations(this.document, selection, this.filePath.split(/[\\/]/u).at(-1) || 'Document.pdf');
    }
    readFontResourceBuffer(resourceId: string) {
        return this.fontResources.read(resourceId, () => readPdfFontResourceFromDocument(this.filePath, this.document, resourceId),'font');
    }
    readImageResourceBuffer(resourceId: string) {
        return this.imageResources.read(resourceId, () => readPdfImageResourceFromDocument(this.filePath, this.document, resourceId, this.options.environmentBonds, this.sharedImages),'image');
    }
    readEncodedImageResourceBuffer(resourceId: string) {
        const { stream, parsedResource, inline } = resolvePdfImageStream(this.document, resourceId);
        if (stream.dict.entries.F !== undefined) throw new Error('外部图像流不可直接提取');
        if (this.document.model.security.encrypted && summarizePdfAccess(this.document.model)?.copy!==true) {
            throw new Error('PDF 不允许复制图片');
        }
        return { buffer:Buffer.from(stream.data), ref:parsedResource, inline:!!inline,
            hasMask:!!(stream.dict.entries.Mask || stream.dict.entries.SMask || stream.dict.entries.SMaskInData) };
    }
    async readOriginalImageResourceBuffer(resourceId: string) {
        const { stream } = resolvePdfImageStream(this.document, resourceId);
        const objects = this.document.objects;
        const { data } = resolvePdfStreamStorage(objects,stream);
        const context = createPdfImageEncodingContext(objects,this.options.environmentBonds);
        const filter = context.imageFilters(stream.dict);
        const finalFilter = nameValue(isList(filter) ? filter.at(-1) : filter) ?? '';
        const encoding = canonicalPdfStreamFilterName(finalFilter);
        const storedBytes = data.byteLength;
        // JPEG alone cannot carry a separate PDF mask. Reconstruct the
        // original pixel grid and its transparency together for extraction.
        if (stream.dict.entries.Mask || stream.dict.entries.SMask || stream.dict.entries.SMaskInData
            || encoding !== 'DCTDecode' && encoding !== 'JPXDecode') {
            return { ...await this.readImageResourceBuffer(resourceId), storedBytes };
        }

        const buffer = isList(filter) && filter.length > 1
            ? context.decodeStream(stream,{withoutLastFilter:true}) : data;
        const jpeg = buffer[0] === 0xff && buffer[1] === 0xd8;
        const jp2 = buffer.subarray(4, 12).toString('hex') === '6a5020200d0a870a';
        const j2k = buffer[0] === 0xff && buffer[1] === 0x4f && buffer[2] === 0xff && buffer[3] === 0x51;
        const mimeType = encoding === 'DCTDecode' && jpeg ? 'image/jpeg'
            : encoding === 'JPXDecode' && jp2 ? 'image/jp2' : encoding === 'JPXDecode' && j2k ? 'image/j2c' : undefined;
        if (!mimeType) throw new Error('The encoded PDF image did not match its native filter');
        return { mimeType, buffer, storedBytes };
    }
}
export function createPdfPreviewDocumentSource(filePath: string, buffer: Uint8Array, options: ReadPdfOptions = {}): PdfPreviewDocumentSource {
    const ast = parsePdfDocumentAst(buffer, { ...options, repairPageTree: false });
    return new ParsedPdfPreviewDocumentSource(filePath, createPdfRenderDocument(ast), options);
}
export function createPdfPreviewDocumentSourceFromModel(filePath: string, model: PdfDocumentModel, options: ReadPdfOptions & {documentId?:string} = {}) {
    const ast = createPdfDocumentAst(model, { ...optionalField('documentId', options.documentId), repairPageTree:false });
    return new ParsedPdfPreviewDocumentSource(filePath, createPdfRenderDocument(ast), options);
}
export function createPdfPreviewDocumentSourceFromAst(filePath: string, ast: PdfDocumentAst, options: ReadPdfOptions & {documentId?:string} = {}, editable = true) {
    return new ParsedPdfPreviewDocumentSource(filePath, createPdfRenderDocument(ast, editable), options);
}
function readPdfFontResourceFromDocument(filePath: string, document: ParsedPdfDocument, resourceId: string): PdfFontResourceBuffer {
    const parsed = parsePdfFontResourceId(resourceId);
    if (!parsed) {
        throw new Error(`PDF font resource not found: ${resourceId}`);
    }
    const fontObject = document.objects.get(objectKey(parsed.objectNumber, parsed.generationNumber));
    const fontDict = dictFromValue(fontObject ? resolveValue(document.objects, fontObject.value) : undefined);
    if (!fontDict) {
        throw new Error(`PDF font resource not found: ${resourceId}`);
    }
    const fontRef: PdfRefValue = {
        kind: 'ref' as const,
        objectNumber: parsed.objectNumber,
        generationNumber: parsed.generationNumber,
    };
    const displayName = nameValue(dictValue(document.objects, fontDict, 'BaseFont')) ?? resourceId;
    const descriptor = pdfFontDescriptorForFont(document.objects, fontDict);
    const fontFile = pdfFontFileStreamForDescriptor(document.objects, descriptor,fontDict);
    if (!fontFile) {
        throw new Error(`PDF font resource has no embedded font file: ${resourceId}`);
    }
    const font = createPdfFontDefinition(document.objects, resourceId, fontDict, fontRef);
    const decoded = decodePdfStream(fontFile.stream, document.objects);
    const subtype = nameValue(fontFile.stream.dict.entries.Subtype);
    const output = fontFile.sourceKind === 'FontFile3' && (subtype === 'Type1C' || subtype === 'CIDFontType0C' || !subtype)
        ? buildOpenTypeFromCff(decoded, font, descriptor)
        : decoded;
    return {
        mimeType: fontFile.mimeType,
        format: fontFile.format,
        buffer: output,
        source: {
            kind: 'pdf-font-resource',
            pdfFilePath: filePath,
            resourceId,
            displayName,
        },
    };
}
function resolvePdfImageStream(document: ParsedPdfDocument, resourceId: string) {
    const inline = parsePdfInlineImageResourceId(resourceId);
    if (inline) {
        const page = document.pages[inline.pageNumber - 1];
        const contents = page?.dict.entries.Contents;
        const resolved = resolveValue(document.objects, contents);
        const parts = isList(resolved) ? resolved : [contents];
        const reference = parts.find(ref => isPdfRef(ref)
            && ref.objectNumber === inline.objectNumber && ref.generationNumber === inline.generationNumber);
        const content = isPdfRef(reference) ? streamFromValue(resolveValue(document.objects, reference)) : undefined;
        const node = content && isPdfRef(reference) ? document.readContentStreamAst?.(content, reference, 0).nodes[inline.operatorIndex] : undefined;
        if (node?.operator === 'BI' && node.inlineImage?.spans.ei) {
            return { parsedResource:inline, stream:{ kind:'stream' as const, dict:node.inlineImage.dict, data:node.inlineImage.data }, inline:true };
        }
        throw new Error(`PDF image resource not found: ${resourceId}`);
    }
    const parsedResource = parsePdfImageResourceId(resourceId);
    if (!parsedResource) {
        throw new Error(`PDF image resource not found: ${resourceId}`);
    }
    const object = document.objects.get(objectKey(parsedResource.objectNumber, parsedResource.generationNumber));
    const stream = streamFromValue(object ? resolveValue(document.objects, object.value) : undefined);
    if (!stream || nameValue(stream.dict.entries.Subtype) !== 'Image') {
        throw new Error(`PDF image resource not found: ${resourceId}`);
    }
    return { parsedResource, stream };
}
function readPdfImageResourceFromDocument(filePath: string, document: ParsedPdfDocument, resourceId: string, environmentBonds: PdfEnvironment | undefined, sharedImages: ImageCache): PdfImageResourceBuffer {
    const { parsedResource, stream, inline } = resolvePdfImageStream(document, resourceId);
    const resources = document.pages[parsedResource.pageNumber - 1]?.resources;
    const imageEncodingContext = createPdfImageEncodingContext(document.objects, environmentBonds, resources);
    const mimeType = inline ? 'image/png' : pdfImageMimeType(imageEncodingContext, stream);
    let imageBuffer: Buffer;
    if (mimeType === 'image/png') {
        // Resource IDs include the placement page. Reuse the image bytes across
        // placements only for self-contained colour spaces in this one AST.
        // Weak values keep ownership with the bounded resource cache or caller.
        const entries=stream.dict.entries;
        const independent=sharedImages && !inline && !resources?.entries?.ColorSpace
            && !entries.SMask && !entries.Mask && isList(imageEncodingContext.resolve(entries.ColorSpace));
        const prior=independent && sharedImages.get(stream)?.deref();
        imageBuffer = prior ? Buffer.from(prior) : encodePdfImageStreamAsPng(imageEncodingContext, stream);
        if (independent) sharedImages.set(stream,new WeakRef(imageBuffer));
    }
    else if (mimeType.startsWith('image/')) {
        imageBuffer = stream.data;
    }
    else {
        throw new Error(`PDF image resource is not directly readable image data: ${resourceId}`);
    }
    return {
        mimeType,
        buffer: imageBuffer,
        source: {
            kind: 'pdf-image-resource',
            pdfFilePath: filePath,
            resourceId,
            pageNumber: parsedResource.pageNumber,
            name: parsedResource.name,
        },
    };
}
