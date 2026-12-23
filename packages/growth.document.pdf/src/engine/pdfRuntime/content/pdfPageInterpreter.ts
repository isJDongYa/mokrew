import type { PdfEnvironment } from '../pdfTypes.js';
import type {
  ParsedPdfDocument, ParsedPdfPage, PdfColorOperatorContext, PdfContentAstNode, PdfContentStreamAst,
  PdfDecodedTextRun, PdfDisplayDiagnosticSnapshot, PdfFontDefinition, PdfGlyphResourceRegistry,
  PdfImageResourceSnapshot, PdfPageGraphicsStateStackEntry, PdfPageInterpretation,
  PdfPageOperationSnapshot, PdfRenderOpSnapshot, PdfTextItemSnapshot,
} from '../pdfTypes.js';
import type { PdfDictValue, PdfRefValue, PdfStreamValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { privateValue } from '../privateEntries.js';
import { pdfColorFallbacks } from './pdfColorFallbacks.js';
import { readPdfEditableOcrBlock } from '../editing/pdfOcrTextLayer.js';
import { pdfFormOccurrenceProperties } from '../editing/pdfFormObjectEditing.js';
import { assertPageOwnedContentStream, pageContentSources, pdfLocalFormTextProgram } from '../editing/pdfPageTextEditing.js';
import { appendPdfContentDiagnostics } from './pdfContentDiagnostics.js';
import { createPdfContentOperationSnapshot,pdfMarkedContentLanguage } from './pdfContentOperationSnapshot.js';
import { parsePdfContentStreamAst } from './pdfContentStream.js';
import { createPdfPageContentSequence } from '../document/pdfDocumentContentAst.js';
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
import { invertPdfMatrix, multiplyPdfMatrix, IDENTITY_PDF_MATRIX, isIdentityPdfMatrix as isIdentityMatrix } from '../geometry/pdfGeometry.js';
import { pdfPageUserSpaceTransform as pageUserSpaceTransform } from '../geometry/pdfPageGeometry.js';
import { isPdfName, isPdfRef, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { resolvePdfValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { createPdfMarkedTextState } from './pdfMarkedText.js';
import { createPdfPathHitCollector, pdfVectorShapeKey } from './pdfPathHitGeometry.js';
import { appendPdfHitPath } from './pdfGlyphHitGeometry.js';
export function interpretPdfPage(filePath: string, document: ParsedPdfDocument, page: ParsedPdfPage, glyphResources: PdfGlyphResourceRegistry = createPdfGlyphResourceRegistry(), environmentBonds: PdfEnvironment | undefined, layerOptions: Record<string, any> | undefined, textGeometry?: string, analysis?: Record<string, any>, textBlockObserver?: (run: any) => void): PdfPageInterpretation {
    const pageTextItems: PdfTextItemSnapshot[] = [];
    let remainingOperations = 1_000_000;
    let textItems = pageTextItems;
    const images = new Map<string, PdfImageResourceSnapshot>();
    const diagnostics: PdfDisplayDiagnosticSnapshot[] = [];
    let renderOps: PdfRenderOpSnapshot[] = [];
    const operations: PdfPageOperationSnapshot[] = [];
    const markedText = createPdfMarkedTextState();
    const pathHit=textGeometry==='hit' ? createPdfPathHitCollector(document.inspectLayerGeometry===true || document.inspectObjectPaths===true) : undefined;
    const formHits: Record<string, any>[] = [];
    const sharedTextStreams=new Set();
    if (document.canonicalEditTargets) {
        const seen=new Set();
        for (const source of pageContentSources(document as typeof document & Parameters<typeof pageContentSources>[0],page)) {
            if (seen.has(source.key)) sharedTextStreams.add(source.key);
            seen.add(source.key);
            try { assertPageOwnedContentStream(document as typeof document & Parameters<typeof assertPageOwnedContentStream>[0],page,source); }
            catch { sharedTextStreams.add(source.key); }
        }
    }
    let activeOcr: any;
    let graphicsStack: PdfPageGraphicsStateStackEntry[] = [];
    const reportStack=(code: string,operator: string,ref: PdfRefValue,operation: PdfContentAstNode,index: number,depth: number)=>{
        if (diagnostics.length>=1000) return;
        diagnostics.push({source:'pdf-content',severity:'error',code:'pdf-content.'+code,
            pageNumber:page.pageNumber,operator,depth,operatorIndex:index,
            stream:ref?[ref.objectNumber,ref.generationNumber]:undefined,
            sourceSpan:operation?.sourceSpan,scope:activeResourceScope.map(s=>s.kind),
            message:operator==='Q'?'Unmatched Q in this graphics scope':'Graphics state q was not restored in this scope'});
    };
    const closeStack=()=>{
        if (!graphicsStack.length) return;
        const first=graphicsStack[0]!.opened;
        reportStack('unclosed-save','q',first.ref,first.operation,first.index,graphicsStack.length);
        for (let count=graphicsStack.length;count>0;count--) renderOps.push({type:'restore'});
        graphicsStack.length=0;
    };
    const activeType3Glyphs = new Set();
    const resourceStack: PdfDictValue[] = [page.resources];
    const initialCtm = pageUserSpaceTransform(page);
    const graphicsState = createInitialPdfGraphicsState(initialCtm);
    const defaultSpace=invertPdfMatrix(initialCtm);
    const textOperationState = initialPdfTextOperationState();
    const pathState = initialPdfPathState();
    const optionalContent = createPdfOptionalContentVisibilityContext(document, layerOptions, analysis?.includeHidden === true || document.agentReading && layerOptions?.mode==='all');
    let activeContentSource: any;
    let activeContentNodes: any;
    let activeOperatorIndex = -1;
    const colors=pdfColorFallbacks(diagnostics,page.pageNumber,graphicsState,()=>{
        const op=activeContentNodes?.[activeOperatorIndex];
        const components=op?.operands?.filter((c: any)=>typeof c==='number'&&Number.isFinite(c)).length;
        return {nodeId:op?.meta?.nodeId,operator:op?.operator,operatorIndex:activeOperatorIndex,intent:graphicsState.renderingIntent,
            ...(components?{components}:{}),
            stream:activeContentSource ? [activeContentSource.objectNumber,activeContentSource.generationNumber] : undefined};
    });
    const host=environmentBonds;
    environmentBonds={...host,requireById:(name: string)=>host?.requireById?.(name),pdfColorHost:host??null,pdfColorFallback:colors.note};
    let activeResourceScope: any[] = [];
    let formCalls: any[] = [];
    const inspectForm = () => document.inspectObjectPaths && formCalls.length && formCalls.every(call=>call?.edge);
    const hitSource = () => activeContentSource ?? (inspectForm() ? activeResourceScope.at(-1) : undefined);
    const nestedSource = () => inspectForm() ? {formPath:{calls:formCalls.map(call=>call.edge)}} : {};
    const imageClips = () => {
        if (!pathHit) return;
        if (!activeResourceScope.length || inspectForm()) return pathHit.reserveHit(4) ?? null;
        if (formCalls.length !== activeResourceScope.length || formCalls.some(call=>!call?.clip || call.unsafeClip)) return null;
        const clips = pathHit.reserveHit(4 + formCalls.reduce((n,call)=>n+call.clip.points.length,0));
        return clips && clips.length + formCalls.length <= 64 ? [...clips,...formCalls.map(call=>call.clip)] : null;
    };
    let activeVectorLayer = false;
    const groups=page.dict.entries.MokrewShapeGroups;
    const membership=new Map<string,number>();
    if (Array.isArray(groups)) groups.forEach((group,index)=>{
        if (!Array.isArray(group) || group.length<2 || group.length>1000) return;
        for (const item of group) if ((item as { kind?: string })?.kind==='ref') membership.set(objectKey((item as { objectNumber: number }).objectNumber,(item as { generationNumber: number }).generationNumber),index+1);
    });
    let activeStreamIndex = -1;
    let patternBaseCtm = initialCtm;
    let pageCompatibilityDepth = 0;
    const nextPageStream=createPdfPageContentSequence(page.pageNumber,index=>{
        document.querySignal?.throwIfAborted();
        const stream=page.contents[index],ref=contentEntries[index];
        return stream && isPdfRef(ref) ? readContentAst(stream,ref) : undefined;
    });
    let unreadableContent;
    const readContentAst = (content: PdfStreamValue | string, reference: PdfRefValue | undefined, compatibilityDepth = 0) => {
        if (isPdfStream(content)) {
            return document.readContentStreamAst?.(content, reference, compatibilityDepth)
                ?? parsePdfContentStreamAst(decodePdfStream(content, document.objects), compatibilityDepth);
        }
        return parsePdfContentStreamAst(content, compatibilityDepth);
    };
    const operationSelection = (operation: PdfContentAstNode) => {
        const nodeId = operation.meta?.nodeId;
        return nodeId && document.astRevision ? { ...document.astRevision, nodeId,
            ...(operation.fragments ? {continued:true} : {}) } : undefined;
    };
    const recordOperation = (operation: PdfContentAstNode, resources: PdfDictValue, resourceScope: any, source?: PdfRefValue) => {
        const record=createPdfContentOperationSnapshot(operation, {
            pageNumber: page.pageNumber,
            resources: resourceScope,
            ...(source ? { contentReference: [source.objectNumber, source.generationNumber] } : {}),
        }, resources, document.objects);
        if (Number.isSafeInteger(record.markedContent?.properties?.MCID) && defaultSpace) {
            // Capture the state at BDC, before a nested q or colour change.
            const [a,b,c,d]=multiplyPdfMatrix(defaultSpace,graphicsState.ctm);
            const area=Math.abs(a*d-b*c);
            const width=graphicsState.lineWidth*area;
            record.markedContent!.initialStyle={
                ...(graphicsState.fillColorSpace!=='Pattern' && Array.isArray(graphicsState.fillColor)
                    ? {fillColor:[...graphicsState.fillColor]}:{}),
                ...(area>0 ? {horizontal:width/Math.hypot(a,b),vertical:width/Math.hypot(c,d)}:{}),
            };
        }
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
        environmentBonds:host,
    });
    const withSoftMaskRenderOps = (commands: PdfRenderOpSnapshot[], run: () => void) => {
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
    const interpretSoftMaskGroupCommands = (stream: PdfStreamValue) => (interpretPdfSoftMaskGroupCommands({
        document,
        graphicsState,
        pathState,
        resourceStack,
        currentResources,
        processContent,
        withRenderOps: withSoftMaskRenderOps,
    }, stream));
    const handleOperator = (operation: PdfContentAstNode, record: PdfPageOperationSnapshot) => {
        const { operator, operands } = operation;
        const astSelection = operationSelection(operation);
        const editSelection = document.canonicalEditTargets && !operation.operandSources && !operation.fragments ? astSelection : undefined;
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
                if (graphicsState.renderingIntent!==previousIntent) refreshPdfManagedColors({renderOps,state:graphicsState,objects:document.objects,environmentBonds} as PdfColorOperatorContext);
            }
            return;
        }
        if (applyPdfMarkedContentVisibility(optionalContent, operator, operands, currentResources())) {
            if(operator==='BMC' || operator==='BDC') markedText.begin(record,textItems,optionalContent.isVisible(),
                pdfMarkedContentLanguage(operands,currentResources(),document.objects));
            else if(operator==='EMC') markedText.end();
            return;
        }
        if (!optionalContent.isVisible()) {
            return;
        }
        colors.before(operator,textOperationState.textState?.renderingMode);
        if (operator==='Q' && !graphicsStack.length) {
            reportStack('unmatched-restore',operator,activeContentSource ?? activeResourceScope.at(-1),operation,activeOperatorIndex,0);
            return;
        }
        if (operator==='q' && graphicsStack.length>=2048) throw new RangeError('PDF graphics state nesting limit exceeded on page '+page.pageNumber);
        if (applyPdfPageGraphicsStateStackOperator({ renderOps, graphicsState, textOperationState, graphicsStack, initialCtm }, operator)) {
            if (operator==='q') graphicsStack.at(-1)!.opened={ref:activeContentSource ?? activeResourceScope.at(-1),operation,index:activeOperatorIndex};
            if (!activeResourceScope.length || inspectForm()) pathHit?.stack(operator);
            return;
        }
        if (applyPdfGraphicsStateParameterOperator(renderOps, graphicsState, operator, operands)) {
            if (operator==='ri') refreshPdfManagedColors({renderOps,state:graphicsState,objects:document.objects,environmentBonds} as PdfColorOperatorContext);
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
                observeContent: (contentAst: PdfContentStreamAst) => appendPdfContentDiagnostics(diagnostics, contentAst, page.pageNumber),
                observeOperation: (patternOperation: PdfContentAstNode, resources: PdfDictValue, patternScope: any[]) =>
                    recordOperation(patternOperation, resources, [...activeResourceScope, ...patternScope]),
            }, activeColorSpace, isStroke, patternOperands),
        }, operator, operands)) {
            return;
        }
        markedText.observe(operator,operands,graphicsState.ctm,activeOperatorIndex,astSelection?.nodeId);
        const nextCommand = renderOps.length;
        if (applyPdfPathOperator(renderOps, pathState, operator, operands)) {
            if (pathHit && (!activeResourceScope.length || inspectForm())) {
                const anchor=document.inspectObjectPaths ? {...astSelection,...nestedSource()} : document.inspectLayerGeometry ? astSelection : editSelection;
                pathHit.observe(renderOps.slice(nextCommand),graphicsState,
                    hitSource(),activeOperatorIndex,operation.sourceSpan,activeVectorLayer,operations.length,(activeVectorLayer && activeContentSource ?
                        {...anchor,groupId:membership.get(objectKey(activeContentSource.objectNumber,activeContentSource.generationNumber))} : anchor)!,operator);
            }
            if (analysis?.pathPaint) {
                const paint = renderOps.slice(nextCommand).find(command => ['fill', 'stroke', 'fillStroke'].includes(command.type));
                if (paint) analysis.pathPaint(paint);
            }
            return;
        }
        if (applyPdfTextStateOperator(textOperationState, operator, operands)) {
            if (operator === 'BT') renderOps.push({ type: 'beginText' });
            if (operator === 'ET') renderOps.push({ type: 'endText' });
            if (pathHit && (!activeResourceScope.length || inspectForm())) {
                if (operator==='BT') pathHit.beginText();
                if (operator==='ET') pathHit.endText();
            }
            return;
        }
        const sharedText=activeContentSource && sharedTextStreams.has(objectKey(activeContentSource.objectNumber,activeContentSource.generationNumber));
        const inForm=activeResourceScope.some(scope=>scope.kind==='form');
        const formText=inForm && editSelection && !activeOcr && formCalls.length===activeResourceScope.length
            && formCalls.at(-1)?.localText && formCalls.every(call=>call?.safe && !call.unsafeClip);
        const textRestriction=operation.fragments ? 'continued-stream' : operation.operandSources ? 'split-operands' :
            inForm && !formText ? 'form-content' : sharedText ? 'shared-stream' : undefined;
        if (applyPdfTextShowingOperator({
            renderOps,
            textItems,
            graphicsState,
            textOperationState,
            currentFont: fontResolver.currentFont,
            agentReading: document.agentReading,
            fontDiagnostics: document.fontDiagnostics,
            diagnostics, pageNumber: page.pageNumber,
            glyphDetails: document.glyphDetails,
            inspectGlyphs: document.inspectGlyphs,
            slideObjects: document.slideObjects,
            measureInk: document.measureInk,
            appendType3Glyphs: (font: PdfFontDefinition, decoded: PdfDecodedTextRun, glyphHits: any[]) => appendPdfType3Glyphs({
                objects: document.objects,
                renderOps,
                graphicsState,
                graphicsStack,
                resourceStack,
                pathState,
                textOperationState,
                activeType3Glyphs: activeType3Glyphs as Set<PdfStreamValue>,
                processContent,
            }, font, decoded, glyphHits),
            addGlyphPathResource: glyphResources.addGlyphPathResource,
            collectTextClip:pathHit && (!activeResourceScope.length || inspectForm()) ? pathHit.glyphClip : undefined,
            textGeometry,
            semanticTag: markedText.tag(),
            editorTextStyle: markedText.editorStyle(),
            textRestriction,
            ocr: activeOcr,
            textSource: {
                span: operation.sourceSpan,
                operatorIndex: activeOperatorIndex,
                reference: activeContentSource ?? activeResourceScope.at(-1),
                ...(inForm && formCalls.length===activeResourceScope.length && formCalls.every(call=>call?.edge)
                    ? {formPath:{calls:formCalls.map(call=>call.edge)}} : {}),
                appearance: activeResourceScope.find(scope=>scope.kind==='annotation-appearance' ||
                    scope.kind==='generated-annotation-appearance')?.kind,
                astSelection,
            },
            traceText: analysis && ((run: import('../pdfTypes.js').PdfTextTrace) => analysis.text({ ...run, stream: activeContentSource,
                operatorIndex: activeOperatorIndex, ctm: [...graphicsState.ctm], lineWidth: graphicsState.lineWidth,
                miterLimit: graphicsState.miterLimit, textLineMatrix:textOperationState.textLineMatrix })),
            observeText: textBlockObserver && activeContentSource && !activeResourceScope.length && !activeOcr
                && textOperationState.inTextObject ? (run => textBlockObserver({ ...run, stream: activeContentSource,
                    operatorIndex: activeOperatorIndex, ctm: graphicsState.ctm })) : undefined,
            currentEditTarget: (textOperandIndex) => {
                if (formText) {
                    const calls=formCalls.map(call=>call.edge), owner=activeResourceScope.at(-1);
                    const leaf={...editSelection,operatorIndex:activeOperatorIndex,textOperandIndex,
                        streamObjectNumber:owner.objectNumber,streamGenerationNumber:owner.generationNumber};
                    return {...calls[0],textOperandIndex,formText:{calls,leaf}};
                }
                return activeContentSource && !activeOcr && !textRestriction ? {
                    streamObjectNumber: activeContentSource.objectNumber,
                    streamGenerationNumber: activeContentSource.generationNumber,
                    operatorIndex: activeOperatorIndex,
                    textOperandIndex,
                    ...editSelection,
                } : undefined;
            },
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
            currentImageClips: imageClips,
            streamIndex:activeStreamIndex,
            formInvocation(reference: PdfRefValue, name: string, stream: PdfStreamValue, bbox: number[], matrix: number[]) {
                const owner = activeContentSource ?? activeResourceScope.at(-1);
                if (!owner?.objectNumber || !reference || !bbox || !astSelection) return;
                const [x0,y0,x1,y1] = (bbox) as [number, number, number, number];
                const points: any[] = [];
                appendPdfHitPath(points,{type:'rectangle',x:x0,y:y0,width:x1-x0,height:y1-y0},IDENTITY_PDF_MATRIX);
                const entries = stream.dict.entries;
                return {
                    clip:{points,matrix:[...matrix],rule:'nonzero'},
                    safe:!operation.fragments && !['F','Ref','StructParent','StructParents','OPI'].some(key=>Object.hasOwn(entries,key)),
                    edge:{...astSelection,streamObjectNumber:owner.objectNumber,streamGenerationNumber:owner.generationNumber,
                        operatorIndex:activeOperatorIndex,streamIndex:activeStreamIndex,start:operation.sourceSpan.start,
                        end:operation.sourceSpan.end,formName:name,formObjectNumber:reference.objectNumber,
                        formGenerationNumber:reference.generationNumber,bbox:[...bbox],matrix:[...matrix]},
                };
            },
            nestedImage(reference: PdfRefValue, imageName: string) {
                if (!reference || !astSelection || !formCalls.length || formCalls.length!==activeResourceScope.length
                    || formCalls.some(call=>!call)) return;
                const owner=activeResourceScope.at(-1);
                const leaf={nodeId:astSelection.nodeId,operatorIndex:activeOperatorIndex,streamObjectNumber:owner.objectNumber,
                    streamGenerationNumber:owner.generationNumber,imageObjectNumber:reference.objectNumber,
                    imageGenerationNumber:reference.generationNumber,imageName};
                const calls=formCalls.map(call=>call.edge);
                const path={calls,leaf};
                const local=pdfImageEditContext(owner,activeOperatorIndex,activeContentNodes,imageName,astSelection);
                const replace=editSelection && local && formCalls.every(call=>call.safe && !call.unsafeClip);
                return {formPath:path,...(replace ? {replacementTarget:{...calls[0],nested:path}} : {})};
            },
            astSelection,
            formPaint: pathHit && hitSource() && (!activeResourceScope.length || inspectForm()) ? (reference, name, stream, bbox, matrix) => {
                if (formHits.length >= 4000) return;
                const [a,b,c,d] = bbox;
                if (![a,b,c,d].every(Number.isFinite) || a === c || b === d) return;
                const points: any[] = [];
                appendPdfHitPath(points,{type:'rectangle',x:Math.min(a,c),y:Math.min(b,d),width:Math.abs(c-a),height:Math.abs(d-b)}, IDENTITY_PDF_MATRIX);
                const clips = pathHit.reserveHit(points.length);
                if (!clips) return;
                formHits.push({ ...(document.inspectLayerGeometry ? {layerSources:optionalContent.sources!()}:{}),points, matrix:[...matrix], fill:'nonzero', clips,
                    source:{ formName:name, formObjectNumber:reference.objectNumber, formGenerationNumber:reference.generationNumber,
                        streamObjectNumber:hitSource().objectNumber, streamGenerationNumber:hitSource().generationNumber,
                        streamIndex:activeStreamIndex, operatorIndex:activeOperatorIndex, start:operation.sourceSpan.start,
                        end:operation.sourceSpan.end, paintOrder:operations.length,
                        ...(document.inspectObjectPaths ? astSelection : editSelection), ...nestedSource(), ...pdfFormOccurrenceProperties(stream) } });
            } : undefined,
            currentImageEditContext: (imageName: string) => pdfImageEditContext(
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
    const stencilGlyphs = new WeakSet();
    const processContent = (content: PdfStreamValue | string, source: PdfRefValue | undefined, nestedScope?: Record<string, any>, resourceRef?: PdfRefValue, invocation?: Record<string, any>, glyphWidth?: any) => {
        document.querySignal?.throwIfAborted();
        const ref = source ?? resourceRef;
        const at = ref?.objectNumber != null ? ref.objectNumber+' '+ref.generationNumber+' R' : 'page '+page.pageNumber;
        if (nestedScope?.kind==='form' && nestedScope.objectNumber != null &&
            activeResourceScope.some(parent=>parent.kind==='form' && parent.objectNumber===nestedScope.objectNumber &&
                parent.generationNumber===nestedScope.generationNumber)) {
            throw Object.assign(new RangeError('PDF Form cycle at '+at),
                {code:'PDF_CONTENT_CYCLE',stage:'form',at});
        }
        const previousCalls = formCalls;
        if (nestedScope) formCalls = [...formCalls,invocation];
        const previousSource = activeContentSource;
        const previousNodes = activeContentNodes;
        const previousOperatorIndex = activeOperatorIndex;
        const previousScope = activeResourceScope;
        const previousPatternBase = patternBaseCtm;
        const pageStream = nestedScope === undefined;
        // A page's /Contents array is one continuous program. A form,
        // appearance, mask or glyph is an isolated child program.
        const parentStack=graphicsStack;
        const parentText=pageStream ? undefined : {...textOperationState,textState:{...textOperationState.textState},
            textMatrix:[...textOperationState.textMatrix],textLineMatrix:[...textOperationState.textLineMatrix]};
        if (!pageStream) graphicsStack=[];
        const leaveNested = !pageStream ? markedText.enterNested() : undefined;
        const leaveGeometry = !pageStream && document.inspectObjectPaths ? pathHit?.enterForm(invocation?.clip) : undefined;
        if (nestedScope) {
            activeResourceScope = [...activeResourceScope, nestedScope];
            patternBaseCtm = graphicsState.ctm;
        }
        activeContentSource = source;
        const local = readContentAst(content, source ?? resourceRef, pageStream ? pageCompatibilityDepth : 0);
        const ast = pageStream ? nextPageStream(local,activeStreamIndex,pageCompatibilityDepth,source) : local;
        remainingOperations -= ast.nodes.length;
        if (remainingOperations<0) throw Object.assign(new RangeError('PDF page operation limit at '+at),
            {code:'PDF_CONTENT_LIMIT',stage:'content',at,metric:'operations',limit:1_000_000});
        if (invocation) {
            invocation.unsafeClip = ast.nodes.some((node: Record<string, any>)=>node.operator==='W' || node.operator==='W*');
            invocation.safe &&= !ast.opaque;
            invocation.localText = invocation.safe && document.canonicalEditTargets && isPdfStream(content)
                && pdfLocalFormTextProgram(document.objects,content,ast);
        }
        if (pageStream && ast.opaque) {
            const problem = ast.diagnostics.find((d: Record<string, any>)=>d.code==='pdf-content.incomplete-inline-image') ?? ast.diagnostics[0];
            const location = source ? source.objectNumber+' '+source.generationNumber+' R' : 'Contents['+activeStreamIndex+']';
            unreadableContent ??= location+' · '+(problem?.message ?? 'PDF page content stream could not be read');
        }
        if (pageStream) pageCompatibilityDepth = ast.compatibilityDepth;
        analysis?.content?.(ast);
        activeContentNodes = ast.nodes;
        appendPdfContentDiagnostics(diagnostics, ast, page.pageNumber);
        const glyphProgram=nestedScope?.kind==='type3-glyph';
        const metrics=glyphProgram ? ast.nodes[0] : undefined;
        const glyphIssue=(code: string,operation: Record<string, any>,message: string)=>diagnostics.push({
            severity:'error',code:'pdf-content.type3-'+code,message,clause:'9.6.4',
            pageNumber:page.pageNumber,operator:operation?.operator,sourceSpan:operation?.sourceSpan,at,
        });
        if (glyphProgram) {
            if (metrics?.operator!=='d0' && metrics?.operator!=='d1') {
                glyphIssue('metrics',metrics,'Type 3 glyph must start with d0 or d1');
            } else if (!metrics.operandError) {
                const [wx,wy,left,bottom,right,top]=metrics.operands;
                if (wy!==0 || Number.isFinite(glyphWidth) && wx!==glyphWidth)
                    glyphIssue('width',metrics,'Glyph displacement does not match its declared horizontal width');
                if (metrics.operator==='d1') {
                    stencilGlyphs.add(nestedScope);
                    if (left>right || bottom>top) glyphIssue('bounds',metrics,'Invalid Type 3 glyph bounding box');
                }
            }
        }
        // The inherited color applies to nested forms as well. Do not let
        // an invalid color operator in one character change adjacent ink.
        const stencil=activeResourceScope.some(scope=>stencilGlyphs.has(scope));
        for (const [operatorIndex, operation] of ast.nodes.entries()) {
            if ((operatorIndex & 255) === 0) document.querySignal?.throwIfAborted();
            activeOperatorIndex = operatorIndex;
            const record = recordOperation(operation, currentResources(), activeResourceScope, source);
            analysis?.operator?.(operation, source, operatorIndex, currentResources(), graphicsState, pathState);
            if (operation.operandError || !operation.supported) continue;
            if (operation.category==='type3-glyph' && operation!==metrics) {
                glyphIssue('metrics',operation,'Glyph metrics must be the first instruction of a Type 3 character');
                continue;
            }
            if (stencil && (operation.category==='color' || operation.operator==='sh'
                || operation.operator==='BI' && operation.inlineImage?.dict.entries.ImageMask!==true)) {
                glyphIssue('color',operation,'A d1 glyph must use the caller’s color');
                continue;
            }
            if (stencil && operation.operator==='Do') {
                const xobjects=resolvePdfValue(document.objects,currentResources()?.entries.XObject);
                const target=resolvePdfValue(document.objects,(xobjects as PdfDictValue | undefined)?.entries?.[operation.operands[0].value]);
                if (isPdfStream(target) && (resolvePdfValue(document.objects,target.dict.entries.Subtype) as {value: string} | undefined)?.value==='Image'
                    && resolvePdfValue(document.objects,target.dict.entries.ImageMask)!==true) {
                    glyphIssue('color',operation,'Only a masked image may paint a d1 glyph');
                    continue;
                }
            }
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
                        currentImageEditContext: (imageName: string) => pdfImageEditContext(source!, operatorIndex, ast.nodes, imageName,
                            document.canonicalEditTargets ? astSelection : undefined),
                    }, operation.inlineImage.dict, operation.inlineImage.data);
                }
                continue;
            }
            if (!document.inspectLayerGeometry) {
                handleOperator(operation, record);
                continue;
            }
            const from=textItems.length, pathStart=pathHit?.items.length ?? 0;
            handleOperator(operation,record);
            if (textItems.length>from || (pathHit?.items.length??0)>pathStart) {
                const conditions=optionalContent.sources!();
                if (!conditions) continue;
                for(let i=from;i<textItems.length;i++) textItems[i]!.layerSources??=conditions;
                for(let i=pathStart;i<(pathHit?.items.length??0);i++) pathHit!.items[i].layerSources??=conditions;
            }
        }
        if (!pageStream) {
            closeStack();
            graphicsStack=parentStack;
            Object.assign(textOperationState,parentText);
        }
        leaveGeometry?.();
        leaveNested?.();
        activeContentSource = previousSource;
        activeContentNodes = previousNodes;
        activeOperatorIndex = previousOperatorIndex;
        formCalls = previousCalls;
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
        const proof=(stream.dict.entries.MokrewRecognition as PdfDictValue)?.entries;
        const recognized=['agent','editor'].includes((proof?.Channel as { value?: string })?.value!) && /^[0-9a-f]{64}$/u.test(proof.Input as string)
            && [proof.RequestRevision,proof.SourceRevision,proof.Line,proof.ReviewCount].every(n=>Number.isSafeInteger(n)&&(n as number)>=0)
            && typeof proof.Languages==='string' && /^[a-zA-Z,-]{1,80}$/u.test(proof.Languages)
            ? {ocrRecognition:{channel:(proof.Channel as { value?: string }).value,revision:proof.RequestRevision,pageRevision:proof.SourceRevision,
                line:proof.Line,input:proof.Input,languages:proof.Languages,reviewed:proof.ReviewCount,confirmed:proof.Confirmed===true}}:{};
        activeOcr = privateValue(stream.dict.entries, 'MokrewOCR') === true ? { source: 'ocr', confidence: privateValue(stream.dict.entries, 'MokrewOCRConfidence'),
            ...(typeof privateValue(stream.dict.entries, 'MokrewOCRCorrected')==='boolean'
                ? {ocrCorrected:privateValue(stream.dict.entries, 'MokrewOCRCorrected')}:{}),
            ...recognized,...(block ? { ocrBlock: block } : {}) } : undefined;
        activeVectorLayer = isPdfName(privateValue(stream.dict.entries, pdfVectorShapeKey));
        processContent(stream, source);
    }
    activeOcr = undefined;
    closeStack();
    if (analysis) {
        if (unreadableContent) throw new Error(unreadableContent);
        return { diagnostics, renderOps } as PdfPageInterpretation;
    }
    if (separatesAnnotations) {
        // Page contents and annotation appearances have independent initial graphics states.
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
        processContent(content: PdfStreamValue | string,source?: PdfRefValue,scope?: Record<string, any>,reference?: PdfRefValue) {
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
        hideReview: layerOptions?.hideReview,
        forms: layerOptions?.forms,
        annotationAppearance:layerOptions?.annotationAppearance,
        environmentBonds,
    });
    return { textItems: pageTextItems, images: Array.from(images.values()), fonts: fontResolver.fonts(), diagnostics, renderResources: glyphResources.snapshot(), renderOps, operations, hiddenAnnotations, unreadableContent,
        ...(pathHit ? {pathHits:pathHit.items,formHits} : {}) };
}
