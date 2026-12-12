// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/pdfEngine.mjs
import { interpretPdfPage } from './content/pdfPageInterpreter.js';
import { createPdfOptionalContentVisibilityContext } from './content/pdfOptionalContentVisibility.js';
import { readPdfPageMeasurements } from './document/pdfAnnotationMeasurement.js';
import { createPdfGlyphResourceRegistry } from './content/pdfGlyphResourceRegistry.js';
import { createPdfImageEncodingContext, decodePdfStream, } from './content/pdfStreamContexts.js';
import { createParsedPdfDocumentFromModel } from './document/pdfParsedDocument.js';
import { assertPdfDocumentAst, createPdfDocumentAst, parsePdfDocumentAst, readPdfDocumentContentStreamAst } from './document/pdfDocumentAst.js';
import { normalizePdfPageLimit, normalizePdfPageOffset, selectPdfPageWindow, } from './document/pdfPageSelection.js';
import { classifyPdfPage, composePdfPageText, searchPdfPageText } from './document/pdfPageSnapshot.js';
import { mergePdfPreviewTextItems } from './display/pdfPreviewTextLayer.js';
import { parsePdfFontResourceId, parsePdfImageResourceId, parsePdfInlineImageResourceId, } from './document/pdfResourceIds.js';
import { encodePdfImageStreamAsPng, pdfImageMimeType, } from './image/pdfImageEncoding.js';
import { pdfPageViewportSize as pageSize, } from './geometry/pdfPageGeometry.js';
import { createPdfFontDefinition, pdfFontDescriptorForFont, pdfFontFileStreamForDescriptor, } from './font/pdfFontDefinition.js';
import { buildOpenTypeFromCff } from './font/pdfCffOpentype.js';
import { createPdfPreviewSnapshotFromDocumentSnapshot } from './display/pdfPreviewSnapshot.js';
import { pdfDictFromValue as dictFromValue, pdfDictValue as dictValue, pdfNameValue as nameValue, pdfStreamFromValue as streamFromValue, resolvePdfValue as resolveValue, } from './syntax/pdfValueAccessors.js';
import { isPdfRef, objectKey, } from './syntax/pdfValues.js';
import { extractPdfPagePresentation } from './document/pdfPresentationStructure.js';
import { serializePdfXfdfFields } from './document/pdfXfdf.js';
import { pdfPageMarkedContent } from './document/pdfLogicalStructure.js';
import { exportPdfAnnotations } from './editing/pdfAnnotationInterchange.js';
import { orderPdfPageText } from './document/pdfReadingOrder.js';
import { canonicalPdfStreamFilterName } from './filters/pdfFilters.js';
import { resolvePdfStreamStorage } from './filters/pdfEmbeddedStreamData.js';
import { projectPdfTextBlocks } from './editing/pdfTextBlockGeometry.js';
function createPdfRenderDocument(ast, canonicalEditTargets = false) {
    assertPdfDocumentAst(ast);
    const { model, documentId, revision } = ast;
    return {
        ...createParsedPdfDocumentFromModel(model),
        model,
        astRevision: Object.freeze({ documentId, revision }),
        canonicalEditTargets,
        astPages: ast.pages,
        readContentStreamAst: (stream, ref, compatibilityDepth) =>
            readPdfDocumentContentStreamAst(model, stream, { ref, compatibilityDepth }),
    };
}

function createDocumentSnapshot(filePath, document, options = {}, glyphResources = createPdfGlyphResourceRegistry()) {
    const pageOffset = normalizePdfPageOffset(options.pageOffset);
    const pageLimit = normalizePdfPageLimit(options.pageLimit);
    const pageSelection = page => {
        const nodeId = document.astPages[page.pageNumber - 1]?.meta?.nodeId;
        return nodeId ? { ...document.astRevision, nodeId } : undefined;
    };
    const pageSizes = document.pages.map((page) => {
        const astSelection = pageSelection(page);
        const size = pageSize(page);
        const presentation = extractPdfPagePresentation(document, page.dict, document.structure.namedDestinations,
            page.inheritance.ancestors, document.version);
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
    const pages = selectPdfPageWindow(document.pages, pageOffset, pageLimit).map((page) => {
        const astSelection = pageSelection(page);
        const blockRuns = (options.textHitGeometry || options.textGeometry==='layout') && document.canonicalEditTargets ? [] : undefined;
        const interpretation = interpretPdfPage(
            filePath,
            document,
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
        const reading=orderPdfPageText(page,interpretation.textItems,document.structure.logicalStructure);
        const text = composePdfPageText(reading.items);
        const measurements=readPdfPageMeasurements(document,page.dict);
        const records = blockRuns ? projectPdfTextBlocks(document.model,page,blockRuns,document.astRevision) : [];
        const textBlockKey = (nodeId, operand) => nodeId + ':' + operand;
        const textBlockIds = new Map(records.flatMap(block => block.members.map(member =>
            [textBlockKey(member.nodeId,member.operand), { id:block.id,start:member.start,end:member.end }])));
        const textItems = records.length ? reading.items.map(item => {
            const target = item.editTarget;
            const member = target && textBlockIds.get(textBlockKey(target.nodeId,target.textOperandIndex));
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
            textItems,
            ...(blockRuns ? { textBlocks:records.map(({members,...block}) => block) } : {}),
            readingOrder: reading.readingOrder,
            images: interpretation.images,
            annotations: (document.structure.pageAnnotations.get(page.pageNumber) ?? []).filter(({ id }) => !interpretation.hiddenAnnotations.has(id)),
            ...(measurements.length ? {measurements} : {}),
            fonts: interpretation.fonts,
            imageCount: interpretation.images.length,
            hasText: text.length > 0,
            hasImages: interpretation.images.length > 0,
            pageKind: classifyPdfPage(text.length > 0, interpretation.images.length),
            diagnostics: interpretation.diagnostics,
            renderResources: interpretation.renderResources,
            renderOps: interpretation.renderOps,
            operations: interpretation.operations,
            ...(interpretation.pathHits ? {pathHits:interpretation.pathHits} : {}),
            ...(interpretation.formHits ? {formHits:interpretation.formHits} : {}),
            markedContent: pdfPageMarkedContent(page, interpretation.operations, document.structure.logicalStructure),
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
        namedDestinations: document.structure.namedDestinations,
        outline: document.structure.outline,
        pageLabelRanges: document.structure.pageLabelRanges,
        pageLabels: document.structure.pageLabels,
        attachments: document.structure.attachments,
        formFields: document.structure.formFields,
        pageLinks: [...document.structure.pageAnnotations.values()].flatMap(items => items.flatMap(item =>
            item.subtype === 'Link' && item.destination?.pageNumber
                ? [{ from: item.pageNumber, to: item.destination.pageNumber }] : [])),
        annotationIndex: [...document.structure.pageAnnotations.values()].flat().filter(item =>
            !['Widget', 'Popup', 'Link'].includes(item.subtype) && (item.screenVisible!==false && !(item.flags & (2 | 32))
                || item.inReplyToRef && item.stateModel === 'Review')),
        annotationTabOrders: document.structure.annotationTabOrders,
        acroForm: document.structure.acroForm,
        fontResources: document.structure.fonts,
        documentMetadata: document.structure.metadata,
        documentLanguage: document.structure.documentLanguage,
        profileDeclarations: document.structure.profileDeclarations,
        profileChecks: document.structure.profileChecks,
        objectMetadata: document.structure.objectMetadata,
        documentParts: document.structure.documentParts,
        catalogResources: document.structure.catalogResources,
        documentInfo: document.structure.documentInfo,
        outputIntents: document.structure.outputIntents,
        nameTrees: document.structure.nameTrees,
        optionalContent: document.structure.optionalContent,
        ...(document.structure.optionalContent ? {
            layerVisibility: createPdfOptionalContentVisibilityContext(document, options.layers).groupVisibility(),
        } : {}),
        logicalStructure: document.structure.logicalStructure,
        viewerPreferences: document.structure.viewerPreferences,
        openDestination: document.structure.openDestination,
        openAction: document.structure.openAction,
        additionalActions: document.structure.additionalActions,
        security: document.security,
        pages,
    };
}
export async function readPdfDocumentBuffer(filePath, buffer, options = {}) {
    const ast = parsePdfDocumentAst(buffer, { ...options, repairPageTree: false });
    return createDocumentSnapshot(filePath, createPdfRenderDocument(ast), options);
}
export async function readPdfDocumentModel(filePath, model, options = {}) {
    const ast = createPdfDocumentAst(model, { documentId:options.documentId, repairPageTree:false });
    return createDocumentSnapshot(filePath, createPdfRenderDocument(ast), options);
}
function cachedResource(cache, capacity, resourceId, load) {
    const existing = cache.get(resourceId);
    if (existing) {
        cache.delete(resourceId);
        cache.set(resourceId, existing);
        return existing;
    }
    const pending = Promise.resolve().then(load);
    cache.set(resourceId, pending);
    while (cache.size > capacity) {
        const oldest = cache.keys().next().value;
        if (oldest === undefined) {
            break;
        }
        cache.delete(oldest);
    }
    void pending.catch(() => {
        if (cache.get(resourceId) === pending) {
            cache.delete(resourceId);
        }
    });
    return pending;
}
class ParsedPdfPreviewDocumentSource {
    filePath;
    document;
    options;
    glyphResources = createPdfGlyphResourceRegistry();
    fontResources = new Map();
    imageResources = new Map();
    constructor(filePath, document, options) {
        this.filePath = filePath;
        this.document = document;
        this.options = options;
    }
    async createPreviewSnapshot(imageUrlBuilder, options = {}, renderResourceVersion = 0) {
        const viewOptions = { ...this.options, ...options };
        const snapshot = createDocumentSnapshot(this.filePath, this.document, viewOptions, this.glyphResources);
        return createPdfPreviewSnapshotFromDocumentSnapshot(snapshot, this.filePath, imageUrlBuilder, this.glyphResources.snapshotSince(renderResourceVersion), viewOptions);
    }
    comparisonSnapshot(page, imageUrlBuilder) {
        const options = { ...this.options, pageOffset: page - 1, pageLimit: 1, textGeometry: true };
        const snapshot = createDocumentSnapshot(this.filePath, this.document, options, this.glyphResources);
        return {
            preview: createPdfPreviewSnapshotFromDocumentSnapshot(snapshot, this.filePath, imageUrlBuilder, this.glyphResources.snapshotSince(0), options),
            runs: snapshot.pages[0]?.textItems ?? [],
        };
    }
    readTextPages(query?: string, pageNumbers?: unknown, unreadable?: number[], search?: { truncated:boolean; signal?:AbortSignal }) {
        if (pageNumbers !== undefined && (!Array.isArray(pageNumbers) || !pageNumbers.length
            || pageNumbers.some(page => !Number.isSafeInteger(page) || page < 1 || page > this.document.pages.length))) {
            throw new RangeError('PDF text export requires a valid page selection');
        }
        const selected = pageNumbers === undefined ? undefined : new Set(pageNumbers);
        const terms = typeof query === 'string' ? query.toLocaleLowerCase() : undefined;
        const pattern = search && query?.trim() ? new RegExp(query.trim().split(/\s+/u)
            .map(term=>term.replace(/[.*+?^${}()|[\]\\]/gu,'\\$&')).join('\\s+'),'giu') : undefined;
        const text = [];
        for (const page of this.document.pages) {
            search?.signal?.throwIfAborted();
            if (selected && !selected.has(page.pageNumber)) continue;
            let interpreted;
            try {
                interpreted = interpretPdfPage(this.filePath, this.document, page, this.glyphResources, this.options.environmentBonds, this.options.layers);
                if (interpreted.unreadableContent) throw new Error(interpreted.unreadableContent);
            } catch (error) {
                if (!unreadable) throw error;
                unreadable.push(page.pageNumber);
                continue;
            }
            const reading=orderPdfPageText(page,interpreted.textItems,this.document.structure.logicalStructure);
            if (pattern && search) {
                const {hits,truncated}=searchPdfPageText(mergePdfPreviewTextItems(reading.items),pattern,10000-text.length);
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
            const fromNative = !fromOcr || composePdfPageText(reading.items.filter(item => item.source !== 'ocr')).toLocaleLowerCase().includes(terms);
            text.push({ page: page.pageNumber, text: value, ...(fromOcr ? { source: fromNative ? 'mixed' : 'ocr' } : {}) });
        }
        return text;
    }
    readFormData() {
        return serializePdfXfdfFields(this.document.structure.formFields);
    }
    readAnnotationData(selection) {
        return exportPdfAnnotations(this.document, selection, this.filePath.split(/[\\/]/u).at(-1) || 'Document.pdf');
    }
    readFontResourceBuffer(resourceId) {
        return cachedResource(this.fontResources, 32, resourceId, () => readPdfFontResourceFromDocument(this.filePath, this.document, resourceId));
    }
    readImageResourceBuffer(resourceId) {
        return cachedResource(this.imageResources, 8, resourceId, () => readPdfImageResourceFromDocument(this.filePath, this.document, resourceId, this.options.environmentBonds));
    }
    async readOriginalImageResourceBuffer(resourceId) {
        const { stream } = resolvePdfImageStream(this.document, resourceId);
        const objects = this.document.objects;
        const { data } = resolvePdfStreamStorage(objects,stream);
        const context = createPdfImageEncodingContext(objects,this.options.environmentBonds);
        const filter = context.imageFilters(stream.dict);
        const finalFilter = (Array.isArray(filter) ? filter.at(-1) : filter)?.value;
        const encoding = canonicalPdfStreamFilterName(finalFilter);
        const storedBytes = data.byteLength;
        if (encoding !== 'DCTDecode' && encoding !== 'JPXDecode') {
            return { ...await this.readImageResourceBuffer(resourceId), storedBytes };
        }

        const buffer = Array.isArray(filter) && filter.length > 1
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
export function createPdfPreviewDocumentSource(filePath, buffer, options = {}) {
    const ast = parsePdfDocumentAst(buffer, { ...options, repairPageTree: false });
    return new ParsedPdfPreviewDocumentSource(filePath, createPdfRenderDocument(ast), options);
}
export function createPdfPreviewDocumentSourceFromModel(filePath, model, options = {}) {
    const ast = createPdfDocumentAst(model, { documentId:options.documentId, repairPageTree:false });
    return new ParsedPdfPreviewDocumentSource(filePath, createPdfRenderDocument(ast), options);
}
export function createPdfPreviewDocumentSourceFromAst(filePath, ast, options = {}) {
    return new ParsedPdfPreviewDocumentSource(filePath, createPdfRenderDocument(ast, true), options);
}
function readPdfFontResourceFromDocument(filePath, document, resourceId) {
    const parsed = parsePdfFontResourceId(resourceId);
    if (!parsed) {
        throw new Error(`PDF font resource not found: ${resourceId}`);
    }
    const fontObject = document.objects.get(objectKey(parsed.objectNumber, parsed.generationNumber));
    const fontDict = dictFromValue(fontObject ? resolveValue(document.objects, fontObject.value) : undefined);
    if (!fontDict) {
        throw new Error(`PDF font resource not found: ${resourceId}`);
    }
    const fontRef = {
        kind: 'ref',
        objectNumber: parsed.objectNumber,
        generationNumber: parsed.generationNumber,
    };
    const displayName = nameValue(dictValue(document.objects, fontDict, 'BaseFont')) ?? resourceId;
    const descriptor = pdfFontDescriptorForFont(document.objects, fontDict);
    const fontFile = pdfFontFileStreamForDescriptor(document.objects, descriptor);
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
function resolvePdfImageStream(document, resourceId) {
    const inline = parsePdfInlineImageResourceId(resourceId);
    if (inline) {
        const page = document.pages[inline.pageNumber - 1];
        const contents = page?.dict.entries.Contents;
        const resolved = resolveValue(document.objects, contents);
        const parts = Array.isArray(resolved) ? resolved : [contents];
        const reference = parts.find(ref => isPdfRef(ref)
            && ref.objectNumber === inline.objectNumber && ref.generationNumber === inline.generationNumber);
        const content = reference && streamFromValue(resolveValue(document.objects, reference));
        const node = content && document.readContentStreamAst(content, reference).nodes[inline.operatorIndex];
        if (node?.operator === 'BI' && node.inlineImage?.spans.ei) {
            return { parsedResource:inline, stream:{ kind:'stream', dict:node.inlineImage.dict, data:node.inlineImage.data }, inline:true };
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
function readPdfImageResourceFromDocument(filePath, document, resourceId, environmentBonds) {
    const { parsedResource, stream, inline } = resolvePdfImageStream(document, resourceId);
    const resources = document.pages[parsedResource.pageNumber - 1]?.resources;
    const imageEncodingContext = createPdfImageEncodingContext(document.objects, environmentBonds, resources);
    const mimeType = inline ? 'image/png' : pdfImageMimeType(imageEncodingContext, stream);
    let imageBuffer;
    if (mimeType === 'image/png') {
        imageBuffer = encodePdfImageStreamAsPng(imageEncodingContext, stream);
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
