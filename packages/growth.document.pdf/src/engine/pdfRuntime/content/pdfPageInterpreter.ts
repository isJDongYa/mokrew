// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/content/pdfPageInterpreter.mjs
import { readPdfEditableOcrBlock } from '../editing/pdfOcrTextLayer.js';
import { pdfFormOccurrenceProperties } from '../editing/pdfFormObjectEditing.js';
import { assertPageOwnedContentStream, pageContentSources } from '../editing/pdfPageTextEditing.js';
import { appendPdfContentDiagnostics } from './pdfContentDiagnostics.js';
import { createPdfContentOperationSnapshot } from './pdfContentOperationSnapshot.js';
import { parsePdfContentStreamAst } from './pdfContentStream.js';
import { appendPdfAnnotationAppearanceCommands } from './pdfAnnotationAppearanceCommands.js';
import { applyPdfColorOperator, refreshPdfManagedColors } from './pdfColorOperations.js';
import { applyPdfExtGState } from './pdfExtGstateOperations.js';
import { applyPdfGraphicsStateParameterOperator, createInitialPdfGraphicsState, restorePdfGraphicsState } from './pdfGraphicsStateOperations.js';
import { createPdfGlyphResourceRegistry } from './pdfGlyphResourceRegistry.js';
import { applyPdfMarkedContentVisibility, createPdfOptionalContentVisibilityContext } from './pdfOptionalContentVisibility.js';
import { applyPdfPageGraphicsStateStackOperator } from './pdfPageGraphicsStateStack.js';
import { createPdfPageFontResolver } from './pdfPageFontResolver.js';
import { applyPdfPathOperator, initialPdfPathState } from './pdfPathOperations.js';
import { interpretPdfSoftMaskGroupCommands } from './pdfSoftMaskGroupCommands.js';
import { decodePdfStream } from './pdfStreamContexts.js';
import { applyPdfTextStateOperator, initialPdfTextOperationState } from './pdfTextOperations.js';
import { applyPdfTextShowingOperator } from './pdfTextShowing.js';
import { appendPdfTilingPatternCommand } from './pdfTilingPatternCommands.js';
import { appendPdfType3Glyphs } from './pdfType3Glyphs.js';
import { appendPdfInlineImage, applyPdfXObjectOperator } from './pdfXobjectOperations.js';
import { pdfImageEditContext } from './pdfImageCommands.js';
import { IDENTITY_PDF_MATRIX, isIdentityPdfMatrix as isIdentityMatrix } from '../geometry/pdfGeometry.js';
import { pdfPageUserSpaceTransform as pageUserSpaceTransform } from '../geometry/pdfPageGeometry.js';
import { isPdfName, isPdfRef, isPdfStream, objectKey } from '../syntax/pdfValues.js';
import { resolvePdfValue } from '../syntax/pdfValueAccessors.js';
import { createPdfMarkedTextState } from './pdfMarkedText.js';
import { createPdfPathHitCollector, pdfVectorShapeKey } from './pdfPathHitGeometry.js';
import { appendPdfHitPath } from './pdfGlyphHitGeometry.js';
export function interpretPdfPage(filePath, document, page, glyphResources = createPdfGlyphResourceRegistry(), environmentBonds, layerOptions, textGeometry, analysis, textBlockObserver?: (run: any) => void) {
    const pageTextItems = [];
    let textItems = pageTextItems;
    const images = new Map();
    const diagnostics = [];
    let renderOps = [];
    const operations = [];
    const markedText = createPdfMarkedTextState();
    const pathHit=textGeometry==='hit' ? createPdfPathHitCollector() : undefined;
    const formHits = [];
    const sharedTextStreams=new Set();
    if (document.canonicalEditTargets) {
        const seen=new Set();
        for (const source of pageContentSources(document,page)) {
            if (seen.has(source.key)) sharedTextStreams.add(source.key);
            seen.add(source.key);
            try { assertPageOwnedContentStream(document,page,source); }
            catch { sharedTextStreams.add(source.key); }
        }
    }
    let activeOcr;
    const graphicsStack = [];
    const activeType3Glyphs = new Set();
    const resourceStack = [page.resources];
    const initialCtm = pageUserSpaceTransform(page);
    const graphicsState = createInitialPdfGraphicsState(initialCtm);
    const textOperationState = initialPdfTextOperationState();
    const pathState = initialPdfPathState();
    const optionalContent = createPdfOptionalContentVisibilityContext(document, layerOptions, analysis?.includeHidden === true);
    let activeContentSource;
    let activeContentNodes;
    let activeOperatorIndex = -1;
    let activeResourceScope = [];
    let activeVectorLayer = false;
    const groups=page.dict.entries.MokrewShapeGroups;
    const membership=new Map<string,number>();
    if (Array.isArray(groups)) groups.forEach((group,index)=>{
        if (!Array.isArray(group) || group.length<2 || group.length>1000) return;
        for (const item of group) if (item?.kind==='ref') membership.set(objectKey(item.objectNumber,item.generationNumber),index+1);
    });
    let activeStreamIndex = -1;
    let patternBaseCtm = initialCtm;
    let pageCompatibilityDepth = 0;
    let unreadableContent;
    const readContentAst = (content, reference, compatibilityDepth = 0) => {
        if (isPdfStream(content)) {
            return document.readContentStreamAst?.(content, reference, compatibilityDepth)
                ?? parsePdfContentStreamAst(decodePdfStream(content, document.objects), compatibilityDepth);
        }
        return parsePdfContentStreamAst(content, compatibilityDepth);
    };
    const operationSelection = operation => {
        const nodeId = operation.meta?.nodeId;
        return nodeId && document.astRevision ? { ...document.astRevision, nodeId } : undefined;
    };
    const recordOperation = (operation, resources, resourceScope, source) => {
        const record=createPdfContentOperationSnapshot(operation, {
            pageNumber: page.pageNumber,
            resources: resourceScope,
            ...(source ? { contentReference: [source.objectNumber, source.generationNumber] } : {}),
        }, resources, document.objects);
        operations.push(record);
        return record;
    };
    if (!isIdentityMatrix(initialCtm)) {
        renderOps.push({ type: 'transform', matrix: [...initialCtm] });
    }
    const currentResources = () => resourceStack[resourceStack.length - 1] ?? page.resources;
    const fontResolver = createPdfPageFontResolver({
        objects: document.objects,
        resourceStack,
        textOperationState,
        currentResources,
        environmentBonds,
    });
    const withSoftMaskRenderOps = (commands, run) => {
        const previousRenderOps = renderOps;
        const previousTextItems = textItems;
        renderOps = commands;
        textItems = [];
        try {
            run();
        }
        finally {
            renderOps = previousRenderOps;
            textItems = previousTextItems;
        }
    };
    const interpretSoftMaskGroupCommands = (stream) => (interpretPdfSoftMaskGroupCommands({
        document,
        graphicsState,
        pathState,
        resourceStack,
        currentResources,
        processContent,
        withRenderOps: withSoftMaskRenderOps,
    }, stream));
    const handleOperator = (operation, record) => {
        const { operator, operands } = operation;
        const astSelection = operationSelection(operation);
        const editSelection = document.canonicalEditTargets ? astSelection : undefined;
        if (operator === 'gs') {
            if (!optionalContent.isVisible()) {
                return;
            }
            const name = operands[operands.length - 1];
            if (isPdfName(name)) {
                const previousIntent=graphicsState.renderingIntent;
                applyPdfExtGState({
                    renderOps,
                    state: graphicsState,
                    textOperationState,
                    objects: document.objects,
                    environmentBonds: document.environmentBonds,
                    resources: currentResources(),
                    resolveSoftMaskGroupCommands: interpretSoftMaskGroupCommands,
                }, name.value);
                if (graphicsState.renderingIntent!==previousIntent) refreshPdfManagedColors({renderOps,state:graphicsState,objects:document.objects,environmentBonds});
            }
            return;
        }
        if (applyPdfMarkedContentVisibility(optionalContent, operator, operands, currentResources())) {
            if(operator==='BMC' || operator==='BDC') markedText.begin(record,textItems,optionalContent.isVisible());
            else if(operator==='EMC') markedText.end();
            return;
        }
        if (!optionalContent.isVisible()) {
            return;
        }
        if (applyPdfPageGraphicsStateStackOperator({ renderOps, graphicsState, textOperationState, graphicsStack, initialCtm }, operator)) {
            if (!activeResourceScope.length) pathHit?.stack(operator);
            return;
        }
        if (applyPdfGraphicsStateParameterOperator(renderOps, graphicsState, operator, operands)) {
            if (operator==='ri') refreshPdfManagedColors({renderOps,state:graphicsState,objects:document.objects,environmentBonds});
            return;
        }
        if (applyPdfColorOperator({
            renderOps,
            state: graphicsState,
            objects: document.objects,
            environmentBonds,
            resources: currentResources(),
            patternBaseCtm,
            appendPatternCommand: ({ activeColorSpace, isStroke, operands: patternOperands }) => appendPdfTilingPatternCommand({
                filePath,
                pageNumber: page.pageNumber,
                objects: document.objects,
                resources: currentResources(),
                renderOps,
                images,
                optionalContent,
                environmentBonds,
                renderingIntent: graphicsState.renderingIntent,
                patternBaseCtm,
                currentCtm: graphicsState.ctm,
                readContentAst,
                observeContent: contentAst => appendPdfContentDiagnostics(diagnostics, contentAst, page.pageNumber),
                observeOperation: (patternOperation, resources, patternScope) =>
                    recordOperation(patternOperation, resources, [...activeResourceScope, ...patternScope]),
            }, activeColorSpace, isStroke, patternOperands),
        }, operator, operands)) {
            return;
        }
        markedText.observe(operator,operands,graphicsState.ctm);
        const nextCommand = renderOps.length;
        if (applyPdfPathOperator(renderOps, pathState, operator, operands)) {
            if (pathHit && !activeResourceScope.length) pathHit.observe(renderOps.slice(nextCommand),graphicsState,
                activeContentSource,activeOperatorIndex,operation.sourceSpan,activeVectorLayer,operations.length,activeVectorLayer && activeContentSource ?
                    {...editSelection,groupId:membership.get(objectKey(activeContentSource.objectNumber,activeContentSource.generationNumber))} : editSelection);
            if (analysis?.pathPaint) {
                const paint = renderOps.slice(nextCommand).find(command => ['fill', 'stroke', 'fillStroke'].includes(command.type));
                if (paint) analysis.pathPaint(paint);
            }
            return;
        }
        if (applyPdfTextStateOperator(textOperationState, operator, operands)) {
            if (operator === 'BT') renderOps.push({ type: 'beginText' });
            if (operator === 'ET') renderOps.push({ type: 'endText' });
            return;
        }
        const sharedText=activeContentSource && sharedTextStreams.has(objectKey(activeContentSource.objectNumber,activeContentSource.generationNumber));
        const textRestriction=activeResourceScope.some(scope=>scope.kind==='form') ? 'form-content' : sharedText ? 'shared-stream' : undefined;
        if (applyPdfTextShowingOperator({
            renderOps,
            textItems,
            graphicsState,
            textOperationState,
            currentFont: fontResolver.currentFont,
            appendType3Glyphs: (font, decoded, glyphHits) => appendPdfType3Glyphs({
                objects: document.objects,
                renderOps,
                graphicsState,
                graphicsStack,
                resourceStack,
                pathState,
                textOperationState,
                activeType3Glyphs,
                processContent,
            }, font, decoded, glyphHits),
            addGlyphPathResource: glyphResources.addGlyphPathResource,
            textGeometry,
            semanticTag: markedText.tag(),
            editorTextStyle: markedText.editorStyle(),
            textRestriction,
            ocr: activeOcr,
            textSource: {
                span: operation.sourceSpan,
                operatorIndex: activeOperatorIndex,
                reference: activeContentSource ?? activeResourceScope.at(-1),
                astSelection,
            },
            traceText: analysis && (run => analysis.text({ ...run, stream: activeContentSource,
                operatorIndex: activeOperatorIndex, ctm: [...graphicsState.ctm], lineWidth: graphicsState.lineWidth,
                miterLimit: graphicsState.miterLimit, textLineMatrix:textOperationState.textLineMatrix })),
            observeText: textBlockObserver && activeContentSource && !activeResourceScope.length && !activeOcr
                && textOperationState.inTextObject ? (run => textBlockObserver({ ...run, stream: activeContentSource,
                    operatorIndex: activeOperatorIndex, ctm: graphicsState.ctm })) : undefined,
            currentEditTarget: (textOperandIndex) => activeContentSource && !activeOcr && !textRestriction ? {
                streamObjectNumber: activeContentSource.objectNumber,
                streamGenerationNumber: activeContentSource.generationNumber,
                operatorIndex: activeOperatorIndex,
                textOperandIndex,
                ...editSelection,
            } : undefined,
        }, operator, operands)) {
            return;
        }
        if (applyPdfXObjectOperator({
            filePath,
            pageNumber: page.pageNumber,
            objects: document.objects,
            renderOps,
            images,
            graphicsState,
            resourceStack,
            pathState,
            currentResources,
            processContent,
            optionalContent,
            environmentBonds,
            imagePaint: analysis?.imagePaint,
            currentPaintOrder: pathHit ? () => operations.length : undefined,
            currentImageClips: pathHit && !activeResourceScope.length ? () => pathHit.reserveHit(4) ?? null : undefined,
            astSelection,
            formPaint: pathHit && !activeResourceScope.length && activeContentSource ? (reference, name, stream, bbox, matrix) => {
                if (formHits.length >= 4000) return;
                const [a,b,c,d] = bbox;
                if (![a,b,c,d].every(Number.isFinite) || a === c || b === d) return;
                const points = [];
                appendPdfHitPath(points,{type:'rectangle',x:Math.min(a,c),y:Math.min(b,d),width:Math.abs(c-a),height:Math.abs(d-b)}, IDENTITY_PDF_MATRIX);
                const clips = pathHit.reserveHit(points.length);
                if (!clips) return;
                formHits.push({ points, matrix:[...matrix], fill:'nonzero', clips,
                    source:{ formName:name, formObjectNumber:reference.objectNumber, formGenerationNumber:reference.generationNumber,
                        streamObjectNumber:activeContentSource.objectNumber, streamGenerationNumber:activeContentSource.generationNumber,
                        streamIndex:activeStreamIndex, operatorIndex:activeOperatorIndex, start:operation.sourceSpan.start,
                        end:operation.sourceSpan.end, paintOrder:operations.length,
                        ...editSelection, ...pdfFormOccurrenceProperties(stream) } });
            } : undefined,
            currentImageEditContext: (imageName) => pdfImageEditContext(
                activeContentSource,
                activeOperatorIndex,
                activeContentNodes ?? [],
                imageName,
                editSelection,
            ),
        }, operator, operands)) {
            return;
        }
    };
    const processContent = (content, source, nestedScope, resourceRef) => {
        const previousSource = activeContentSource;
        const previousNodes = activeContentNodes;
        const previousOperatorIndex = activeOperatorIndex;
        const previousScope = activeResourceScope;
        const previousPatternBase = patternBaseCtm;
        const pageStream = nestedScope === undefined;
        const leaveNested = !pageStream ? markedText.enterNested() : undefined;
        if (nestedScope) {
            activeResourceScope = [...activeResourceScope, nestedScope];
            patternBaseCtm = graphicsState.ctm;
        }
        activeContentSource = source;
        const ast = readContentAst(content, source ?? resourceRef, pageStream ? pageCompatibilityDepth : 0);
        if (pageStream && ast.opaque) {
            unreadableContent ??= ast.diagnostics[0]?.message ?? 'PDF page content stream could not be read';
        }
        if (pageStream) pageCompatibilityDepth = ast.compatibilityDepth;
        analysis?.content?.(ast);
        activeContentNodes = ast.nodes;
        appendPdfContentDiagnostics(diagnostics, ast, page.pageNumber);
        for (const [operatorIndex, operation] of ast.nodes.entries()) {
            activeOperatorIndex = operatorIndex;
            const record = recordOperation(operation, currentResources(), activeResourceScope, source);
            analysis?.operator?.(operation, source, operatorIndex, currentResources(), graphicsState, pathState);
            if (operation.operandError || !operation.supported) continue;
            if (operation.operator === 'BI' && operation.inlineImage) {
                if (optionalContent.isVisible() && operation.inlineImage.spans.ei) {
                    markedText.observe('BI',[],graphicsState.ctm);
                    const astSelection = operationSelection(operation);
                    appendPdfInlineImage({
                        filePath,
                        pageNumber: page.pageNumber,
                        objects: document.objects,
                        renderOps,
                        images,
                        graphicsState,
                        resourceStack,
                        pathState,
                        currentResources,
                        processContent,
                        optionalContent,
                        environmentBonds,
                        astSelection,
                        currentPaintOrder: pathHit ? () => operations.length : undefined,
                        currentImageClips: pathHit && !activeResourceScope.length ? () => pathHit.reserveHit(4) ?? null : undefined,
                        currentImageEditContext: imageName => pdfImageEditContext(source, operatorIndex, ast.nodes, imageName,
                            document.canonicalEditTargets ? astSelection : undefined),
                    }, operation.inlineImage.dict, operation.inlineImage.data);
                }
                continue;
            }
            handleOperator(operation, record);
        }
        leaveNested?.();
        activeContentSource = previousSource;
        activeContentNodes = previousNodes;
        activeOperatorIndex = previousOperatorIndex;
        activeResourceScope = previousScope;
        patternBaseCtm = previousPatternBase;
    };
    const rawContents = page.dict.entries.Contents;
    const resolvedContents = resolvePdfValue(document.objects, rawContents);
    const contentEntries = rawContents === undefined ? [] : Array.isArray(resolvedContents) ? resolvedContents : [rawContents];
    const annotations=resolvePdfValue(document.objects,page.dict.entries.Annots);
    const separatesAnnotations=!analysis && Array.isArray(annotations) && annotations.length>0;
    if (separatesAnnotations) renderOps.push({type:'save'});
    for (const [index, stream] of page.contents.entries()) {
        const raw = contentEntries[index];
        const resolved = isPdfRef(raw) ? resolvePdfValue(document.objects, raw) : raw;
        const source = isPdfRef(raw) && isPdfStream(resolved) ? raw : undefined;
        activeStreamIndex = index;
        if (analysis?.skipStream?.(stream, source, { ctm:graphicsState.ctm, text:textOperationState.textState, pathOpen:pathState.pathOpen })) continue;
        const block = readPdfEditableOcrBlock(stream, source);
        activeOcr = stream.dict.entries.EchoInkOCR === true ? { source: 'ocr', confidence: stream.dict.entries.EchoInkOCRConfidence,
            ...(block ? { ocrBlock: block } : {}) } : undefined;
        activeVectorLayer = isPdfName(stream.dict.entries[pdfVectorShapeKey]);
        processContent(stream, source);
    }
    activeOcr = undefined;
    if (analysis) {
        if (unreadableContent) throw new Error(unreadableContent);
        return { diagnostics, renderOps };
    }
    if (separatesAnnotations) {
        // Page contents and annotation appearances have independent initial graphics states.
        for (let count=graphicsStack.length; count>0; count--) renderOps.push({type:'restore'});
        graphicsStack.length=0;
        renderOps.push({type:'restore'},{type:'endPath'});
        restorePdfGraphicsState(graphicsState,createInitialPdfGraphicsState(initialCtm));
        Object.assign(pathState,initialPdfPathState());
        Object.assign(textOperationState,initialPdfTextOperationState());
    }
    const hiddenAnnotations = appendPdfAnnotationAppearanceCommands({
        document,
        page,
        renderOps,
        graphicsState,
        pathState,
        resourceStack,
        currentResources,
        processContent(content,source,scope,reference) {
            const originalText={...textOperationState};
            Object.assign(textOperationState,initialPdfTextOperationState());
            try { processContent(content,source,scope,reference); }
            finally {
                for (let count=graphicsStack.length;count>0;count--) renderOps.push({type:'restore'});
                graphicsStack.length=0;
                Object.assign(textOperationState,originalText);
            }
        },
        optionalContent,
        usage: layerOptions?.usage,
        comments: layerOptions?.comments,
        forms: layerOptions?.forms,
        annotationAppearance:layerOptions?.annotationAppearance,
        environmentBonds,
    });
    return { textItems: pageTextItems, images: Array.from(images.values()), fonts: fontResolver.fonts(), diagnostics, renderResources: glyphResources.snapshot(), renderOps, operations, hiddenAnnotations, unreadableContent,
        ...(pathHit ? {pathHits:pathHit.items,formHits} : {}) };
}
