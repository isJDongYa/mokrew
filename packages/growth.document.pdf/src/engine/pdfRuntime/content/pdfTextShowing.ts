// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/content/pdfTextShowing.mjs
import { decodeAndMeasurePdfText, pdfNativeTextEditRestriction, pdfTextRenderingModePaints, } from '../font/pdfTextRun.js';
import { multiplyPdfMatrix as multiplyMatrix, pdfMatrixScale as textMatrixScale, } from '../geometry/pdfGeometry.js';
import { appendPdfFontGlyphs, } from './pdfGlyphPainting.js';
import { outlinePdfGlyphHit } from './pdfGlyphHitGeometry.js';
import { lastPdfStringOperand } from './pdfOperatorHelpers.js';
import { advancePdfTextMatrix, showNextPdfTextLine, } from './pdfTextOperations.js';
function appendPdfTextItem(context, rawText, textOperandIndex = 0) {
    if (!rawText) {
        return;
    }
    const font = context.currentFont();
    const textState = context.textOperationState.textState;
    const textMatrix = context.textOperationState.textMatrix;
    const decoded = decodeAndMeasurePdfText(rawText, font, textState);
    if (!decoded.text) {
        context.traceText?.({ rawText, decoded, textMatrix, textState, font, textOperandIndex, outlines: [] });
        return;
    }
    context.observeText?.({ rawText, decoded, textMatrix, textState, font, textOperandIndex });
    const renderTextMatrix = textState.textRise === 0
        ? textMatrix
        : multiplyMatrix(textMatrix, [1, 0, 0, 1, 0, textState.textRise]);
    const matrix = multiplyMatrix(context.graphicsState.ctm, renderTextMatrix);
    const scale = textMatrixScale(matrix);
    const width = decoded.vertical ? Math.max(0,...decoded.glyphs.map(glyph=>glyph.width))*scale : Math.max(0, decoded.advance * scale);
    const height = Math.max(1, Math.abs(decoded.vertical ? decoded.advance : textState.fontSize) * scale);
    const itemIndex = context.textItems.length;
    const { span, operatorIndex, reference, astSelection } = context.textSource;
    const editTarget = context.currentEditTarget?.(textOperandIndex);
    const paintMode = textState.renderingMode;
    const restriction = pdfNativeTextEditRestriction(font, decoded, paintMode) ?? context.textRestriction;
    const editorPainted = [0,2,4,6].includes(paintMode) && context.graphicsState.fillAlpha > 0
        || [1,2,5,6].includes(paintMode) && context.graphicsState.strokeAlpha > 0;
    context.textItems.push({
        text: decoded.text,
        x: matrix[4],
        y: matrix[5],
        width,
        height,
        fontName: font.renderFontName,
        fontSize: textState.fontSize,
        transform: matrix,
        paintsVisibleInk: editorPainted,
        glyphOutlineStatus: 'missing',
        fontSource: font.fontSource ?? undefined,
        fontSubstitution: font.fontSubstitution ?? undefined,
        ...(restriction && !context.ocr ? { nativeEditRestriction:restriction } : {}),
        ...(decoded.vertical ? { writingMode:1,
            verticalGlyphs: verticalGlyphSelection(matrix,decoded.glyphs,textState.fontSize,font.ascent,font.descent) } : {}),
        ...(font.subtype === 'Type0' ? { sourceCodes: decoded.glyphs.map(glyph=>({
            hex:glyph.sourceHex, ...(glyph.cid!==undefined ? {cid:glyph.cid} : {}), unicodeMapped:glyph.unicodeMapped,
        })) } : {}),
        ...(context.textGeometry === true || context.textGeometry==='hit' || context.textGeometry==='layout'
            ? { advances: decoded.glyphs.map(glyph => [glyph.text, glyph.advance, glyph.width]) } : {}),
        ...(context.semanticTag ? {semanticTag:context.semanticTag} : {}),
        ...context.ocr,
        contentSource: {
            start: span.start,
            end: span.end,
            operatorIndex,
            textOperandIndex,
            ...(reference?.objectNumber !== undefined ? { streamReference: [reference.objectNumber, reference.generationNumber] } : {}),
        },
        ...(astSelection ? { astSelection: { ...astSelection, textOperandIndex, start: 0, end: decoded.text.length } } : {}),
        ...(editTarget ? { editTarget, editorAppearance:{
            fontName:font.displayName ?? font.renderFontName,
            color:context.graphicsState.fillColor,
            opacity:context.graphicsState.fillAlpha,
            spacing:textState.charSpacing,
            bold:/Bold/u.test(font.displayName ?? ''), italic:/Italic|Oblique/u.test(font.displayName ?? ''),
            ...context.editorTextStyle,
        } } : {}),
    });
    const hasVisibleGlyphs = decoded.glyphs.some((glyph) => glyph.text.trim().length > 0);
    const outlines = [];
    const angled = matrix[0] <= 0 || matrix[3] <= 0 || Math.abs(matrix[1])+Math.abs(matrix[2])>.0001;
    const glyphHits = context.textGeometry === 'hit' && !context.ocr && (font.subtype==='Type3' || angled) ? [] : undefined;
    const fillOutline = textState.renderingMode===0 || textState.renderingMode===4;
    const traceOutline = context.traceText || glyphHits && fillOutline ? (index, path, transform, sourceKey) => {
        if (context.traceText) outlines[index] = { path, transform, sourceKey };
        if (glyphHits && fillOutline) glyphHits[index]=outlinePdfGlyphHit(path,multiplyMatrix(context.graphicsState.ctm,transform));
    } : undefined;
    const paintOutlines = () => appendPdfFontGlyphs({
        renderOps: context.renderOps, font, decoded, textState, textMatrix,
        addGlyphPathResource: context.addGlyphPathResource, traceOutline,
    });
    let glyphOutlineStatus = 'missing';
    if (font.subtype === 'Type3') {
        const type3 = hasVisibleGlyphs ? context.appendType3Glyphs(font, decoded, glyphHits) : null;
        if (type3?.handled) {
            glyphOutlineStatus = type3.painted ? 'rendered' : 'not-painted';
        }
        else if (!hasVisibleGlyphs || paintOutlines()) {
            glyphOutlineStatus = 'rendered';
        }
    }
    else if (!pdfTextRenderingModePaints(textState.renderingMode)) {
        glyphOutlineStatus = 'not-painted';
        if ((textState.renderingMode === 7 || context.traceText) && hasVisibleGlyphs) paintOutlines();
    }
    else if (!hasVisibleGlyphs) {
        glyphOutlineStatus = 'rendered';
    }
    else if (paintOutlines()) {
        glyphOutlineStatus = 'rendered';
    }
    context.textItems[itemIndex] = {
        ...context.textItems[itemIndex],
        glyphOutlineStatus,
        ...(glyphHits && glyphOutlineStatus==='rendered' && decoded.glyphs.every((glyph,index)=>
            !glyph.text.trim() || glyphHits[index]?.length) ? { glyphHitShapes: glyphHitSpans(decoded.glyphs,glyphHits) } : {}),
    };
    context.traceText?.({ rawText, decoded, textMatrix, textState, font, textOperandIndex, outlines });
    advancePdfTextMatrix(context.textOperationState, decoded.advance, decoded.vertical);
}
function verticalGlyphSelection([a,b,c,d,x,y], glyphs, size, ascent, descent) {
    let position = 0;
    let offset = 0;
    const bounds = [];
    for (const glyph of glyphs) {
        const [left,origin] = glyph.origin;
        const high = position + origin + Math.max(0,ascent)*Math.abs(size)/1000;
        const low = position + origin + Math.min(0,descent)*Math.abs(size)/1000;
        const end = offset + glyph.text.length;
        if (end>offset && high>low && glyph.width) {
            const right=left+glyph.width;
            const points=[[left,high],[right,high],[right,low],[left,low]]
                .flatMap(([u,v])=>[a*u+c*v+x,b*u+d*v+y]);
            bounds.push({start:offset,end,points});
        }
        position+=glyph.advance;
        offset=end;
    }
    return bounds;
}
function glyphHitSpans(glyphs, hits) {
    let offset=0;
    return glyphs.flatMap((glyph,index)=>{
        const start=offset;
        offset+=glyph.text.length;
        return hits[index] ? [{ start,end:offset,fills:hits[index] }] : [];
    });
}
export function applyPdfTextShowingOperator(context, operator, operands) {
    if (operator === 'Tj') {
        appendPdfTextItem(context, lastPdfStringOperand(operands), 0);
        return true;
    }
    if (operator === "'") {
        showNextPdfTextLine(context.textOperationState);
        appendPdfTextItem(context, lastPdfStringOperand(operands), 0);
        return true;
    }
    if (operator === '"') {
        const wordSpacing = operands.find((entry) => typeof entry === 'number')
            ?? context.textOperationState.textState.wordSpacing;
        const charSpacing = operands.filter((entry) => typeof entry === 'number')[1]
            ?? context.textOperationState.textState.charSpacing;
        context.textOperationState.textState = { ...context.textOperationState.textState, wordSpacing, charSpacing };
        showNextPdfTextLine(context.textOperationState);
        appendPdfTextItem(context, lastPdfStringOperand(operands), 0);
        return true;
    }
    if (operator === 'TJ') {
        const array = operands[operands.length - 1];
        if (Array.isArray(array)) {
            let textOperandIndex = 0;
            for (const entry of array) {
                if (typeof entry === 'string') {
                    appendPdfTextItem(context, entry, textOperandIndex);
                    textOperandIndex += 1;
                }
                else if (typeof entry === 'number' && Number.isFinite(entry)) {
                    const vertical=context.currentFont().writingMode===1;
                    const scale=vertical ? 1 : context.textOperationState.textState.horizontalScale/100;
                    advancePdfTextMatrix(context.textOperationState, -entry*context.textOperationState.textState.fontSize*scale/1000,vertical);
                }
            }
        }
        return true;
    }
    return false;
}
