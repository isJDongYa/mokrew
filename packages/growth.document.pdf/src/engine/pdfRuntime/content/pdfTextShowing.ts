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
import type {
  PdfDecodedGlyph, PdfDecodedTextRun, PdfFontDefinition, PdfGlyphPathCommand, PdfMatrix,
  PdfTextItemSnapshot, PdfTextShowingContext, PdfTextTrace, PdfTextState,
} from '../pdfTypes.js';
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { decodeAndMeasurePdfText, pdfNativeTextEditRestriction, pdfTextRenderingModePaints, } from '../font/pdfTextRun.js';
import { multiplyPdfMatrix as multiplyMatrix } from '../geometry/pdfGeometry.js';
import { appendPdfFontGlyphs, } from './pdfGlyphPainting.js';
import { outlinePdfGlyphHit } from './pdfGlyphHitGeometry.js';
import { pdfGlyphBounds } from '../geometry/pdfGlyphBounds.js';
import { lastPdfStringOperand } from './pdfOperatorHelpers.js';
import { advancePdfTextMatrix, showNextPdfTextLine, } from './pdfTextOperations.js';
function describeFont(font: PdfFontDefinition,decoded: PdfDecodedTextRun,state: PdfTextState) {
    const match=font.subtype==='Type3' ? 'type3' : font.fontSource ?? 'unresolved';
    const glyphs=decoded.glyphs.map(glyph=>{
        const gid=font.type1Font ? glyph.type1Index : glyph.glyphIndex ?? glyph.cffGlyphIndex;
        const coverage=font.type1Font ? (glyph.missingGlyph ? 'missing' : 'mapped')
            : gid!=null && gid>0 ? 'mapped' : gid===0 ? 'missing' : 'unknown';
        const advance=gid != null && gid>0 && font.trueTypeFont ? font.trueTypeFont.advanceWidth?.(gid) : null;
        const intrinsic=advance==null || !font.trueTypeFont ? undefined : advance*state.fontSize*state.horizontalScale/(font.trueTypeFont.unitsPerEm*100);
        return {code:glyph.sourceHex,gid,coverage,
            documentWidth:glyph.width,...(intrinsic!==undefined?{intrinsic,delta:intrinsic-glyph.width}:{})};
    });
    return {requested:font.displayName,matched:font.matchedFamily,match,sha256:font.fingerprint?.(),
        fontResource:font.resourceId,subtype:font.subtype,cidSubtype:font.cidFontSubtype,program:font.program,ascent:font.ascent,descent:font.descent,
        mapped:glyphs.filter(g=>g.coverage==='mapped').length,unmapped:glyphs.filter(g=>g.coverage==='missing').length,
        unresolved:glyphs.filter(g=>g.coverage==='unknown').length,glyphs};
}

function appendPdfTextItem(context: PdfTextShowingContext, rawText: string, textOperandIndex = 0): void {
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
    // The two axes can have different lengths and need not be perpendicular.
    // Keep the native matrix for painting. The selection basis advances in
    // reading order, even when horizontal scale reverses the baseline.
    const sx=Math.hypot(matrix[0],matrix[1]),sy=Math.hypot(matrix[2],matrix[3]);
    const reverse=!decoded.vertical && decoded.advance<0;
    const direction=reverse ? -1 : 1;
    const transform=reverse ? [-matrix[0],-matrix[1],...matrix.slice(2)] : matrix;
    const width = decoded.vertical ? decoded.glyphs.reduce((max,g)=>Math.max(max,Math.abs(g.width)),0)*sx : Math.abs(decoded.advance)*sx;
    const height = Math.abs(decoded.vertical ? decoded.advance : textState.fontSize)*sy;
    const itemIndex = context.textItems.length;
    const paintIndex = context.renderOps.length;
    const { span, operatorIndex, reference, astSelection } = context.textSource;
    if (font.type1Font && context.diagnostics) {
        for (const [index,glyph] of decoded.glyphs.entries()) {
            if (context.diagnostics.length>=1000) break;
            if (!glyph.missingGlyph) continue;
            context.diagnostics.push({source:'pdf-font',code:'pdf-font.missing-glyph',severity:'warning',
                ...optionalField('pageNumber', context.pageNumber),sourceSpan:span,operatorIndex,textOperandIndex,
                ...(reference?.objectNumber!==undefined?{streamReference:[reference.objectNumber,reference.generationNumber]}:{}),
                fontResource:font.resourceId,byteOffset:index,...optionalField('sourceHex', glyph.sourceHex),glyphName:glyph.glyphName});
        }
    }
    const editTarget = font.program?.issue ? undefined : context.currentEditTarget?.(textOperandIndex);
    const paintMode = textState.renderingMode;
    const restriction = pdfNativeTextEditRestriction(font, decoded, paintMode) ?? context.textRestriction;
    let offset=0;
    const compound=decoded.glyphs.some(glyph=>glyph.text.length>1) ? decoded.glyphs.flatMap<[number,number]>(glyph=>{
        const first=offset;
        offset+=glyph.text.length;
        return offset>first+1 ? [[first,offset]] : [];
    }) : undefined;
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
        transform,
        ...(reverse ? {textTransform:matrix} : {}),
        ...(textState.textRise ? {readingBaseline:[matrix[4]-matrix[2]*textState.textRise,matrix[5]-matrix[3]*textState.textRise]} : {}),
        paintsVisibleInk: editorPainted,
        glyphOutlineStatus: 'missing',
        ...optionalField('fontSource', font.fontSource ?? undefined),
        ...optionalField('fontSubstitution', font.fontSubstitution ?? undefined),
        ...(context.fontDiagnostics ? {fontDiagnostics:describeFont(font,decoded,textState)} : {}),
        ...(restriction && !context.ocr ? { nativeEditRestriction:restriction } : {}),
        ...(compound ? {compoundGlyphRanges:compound} : {}),
        ...(decoded.vertical ? { writingMode:1,
            verticalGlyphs: verticalGlyphSelection(matrix,decoded.glyphs,textState.fontSize,font.ascent ?? 800,font.descent ?? -200) } : {}),
        ...(context.glyphDetails ? {glyphPositions:pdfGlyphPositions(matrix,decoded,textState.fontSize)} : {}),
        ...(context.agentReading ? { renderingMode:paintMode, ...optionalField('language', context.semanticTag?.language),
            style:{color:context.graphicsState.fillColor, strokeColor:context.graphicsState.strokeColor, fontSize:textState.fontSize,
                charSpacing:textState.charSpacing,wordSpacing:textState.wordSpacing,scale:textState.horizontalScale,rise:textState.textRise,
                ...context.editorTextStyle}} : {}),
        ...(font.subtype === 'Type0' || context.agentReading ? { sourceCodes: decoded.glyphs.map(glyph=>({
            ...(glyph.missingGlyph?{missingGlyph:true}:{}),
            ...optionalField('hex', glyph.sourceHex), ...(glyph.cid!==undefined ? {cid:glyph.cid} : {}), unicodeMapped:glyph.unicodeMapped,
            ...(context.glyphDetails ? {code:glyph.code,unicode:glyph.text,...optionalField('mapping', glyph.mapping),
                ...(glyph.conflict?{conflict:true}:{}),...(glyph.glyphName?{glyphName:glyph.glyphName}:{}),
                ...(font.subtype==='Type3'?{outlineSource:'Type3'}:{})} : {}),
        })) } : {}),
        ...(compound || context.textGeometry === true || context.textGeometry==='hit' || context.textGeometry==='layout' ||
            (!decoded.vertical && (reverse || matrix[0]<=0 || matrix[3]<=0 || Math.abs(matrix[1])+Math.abs(matrix[2])>.0001))
            ? { advances: decoded.glyphs.map((glyph):[string,number,number] => [glyph.text, direction*glyph.advance, direction*glyph.width]),
                ...(!decoded.vertical && font.markupBounds ? {markupBounds:font.markupBounds} : {}) } : {}),
        ...(context.semanticTag ? {semanticTag:context.semanticTag} : {}),
        ...context.ocr,
        contentSource: {
            ...(context.textSource.formPath ? {formPath:context.textSource.formPath} : {}),
            ...(context.textSource.appearance ? {kind:context.textSource.appearance} : {}),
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
            ...(textState.textRise!==0 ? {risePoints:textState.textRise} : {}),
            bold:/Bold/u.test(font.displayName ?? ''), italic:/Italic|Oblique/u.test(font.displayName ?? ''),
            ...context.editorTextStyle,
        } } : {}),
    });
    const hasVisibleGlyphs = decoded.glyphs.some((glyph) => glyph.text.trim().length > 0);
    const outlines: PdfTextTrace['outlines'] = [];
    const angled = reverse || matrix[0] <= 0 || matrix[3] <= 0 || Math.abs(matrix[1])+Math.abs(matrix[2])>.0001;
    const hitGeometry=context.textGeometry === 'hit' && !context.ocr && (font.subtype==='Type3' || angled);
    const glyphHits: ReturnType<typeof outlinePdfGlyphHit>[] | undefined = hitGeometry || context.inspectGlyphs && font.subtype==='Type3' ? [] : undefined;
    const fillOutline = textState.renderingMode===0 || textState.renderingMode===4;
    const clip=paintMode>=4 && context.collectTextClip;
    let contributesToClip=false;
    const traceOutline = context.traceText || context.glyphDetails || clip || glyphHits && fillOutline ? (index: number, path: PdfGlyphPathCommand[], transform: PdfMatrix, sourceKey: string, gid: number) => {
        const sourceCode=context.textItems[itemIndex]?.sourceCodes?.[index];
        if (context.glyphDetails && sourceCode) Object.assign(sourceCode,{outlineSource:sourceKey,gid});
        if (context.measureInk) {
            const glyph=context.textItems[itemIndex]?.glyphPositions?.[index];
            const m=multiplyMatrix(context.graphicsState.ctm,transform);
            let left=Infinity,bottom=Infinity,right=-Infinity,top=-Infinity;
            // The control polygon bounds the complete Bézier, including any
            // overhang outside the glyph advance and outside the font em.
            const include=(x:number,y:number)=>{
                if(!Number.isFinite(x) || !Number.isFinite(y))return;
                left=Math.min(left,x);right=Math.max(right,x);bottom=Math.min(bottom,y);top=Math.max(top,y);
            };
            for(const op of path) {
                if(op.type==='curveTo') {
                    include(op.x1,op.y1);
                    include(op.x2,op.y2);
                    include(op.x3,op.y3);
                } else if ('x' in op) include(op.x,op.y);
            }
            if(glyph && left<right && bottom<top)glyph.ink={matrix:m,box:[left,bottom,right,top]};
        }
        if (context.traceText) outlines[index] = { path, transform, sourceKey };
        if (paintMode>=4 && path.length)contributesToClip=true;
        if (clip) clip(path,multiplyMatrix(context.graphicsState.ctm,transform));
        if (context.inspectGlyphs || glyphHits && fillOutline) {
            const paths=outlinePdfGlyphHit(path,multiplyMatrix(context.graphicsState.ctm,transform));
            if (context.inspectGlyphs) {
                const bounds=pdfGlyphBounds(paths);
                const position=context.textItems[itemIndex]?.glyphPositions?.[index];
                if (bounds && position) position.outlineBounds=bounds;
            }
            if (glyphHits && fillOutline)glyphHits[index]=paths;
        }
    } : undefined;
    const paintOutlines = () => appendPdfFontGlyphs({
        renderOps: context.renderOps, font, decoded, textState, textMatrix,
        addGlyphPathResource: context.addGlyphPathResource, ...(traceOutline !== undefined && { traceOutline }),
    });
    let glyphOutlineStatus: PdfTextItemSnapshot['glyphOutlineStatus'] = 'missing';
    if (font.subtype === 'Type3') {
        const type3 = hasVisibleGlyphs ? context.appendType3Glyphs(font, decoded, glyphHits) : null;
        if ((type3)?.handled) {
            glyphOutlineStatus = type3.painted ? 'rendered' : 'not-painted';
        }
        else if (!hasVisibleGlyphs || paintOutlines()) {
            glyphOutlineStatus = 'rendered';
        }
    }
    else if (!pdfTextRenderingModePaints(textState.renderingMode)) {
        glyphOutlineStatus = 'not-painted';
        if ((textState.renderingMode === 7 || context.traceText || context.inspectGlyphs) && hasVisibleGlyphs) paintOutlines();
    }
    else if (!hasVisibleGlyphs) {
        glyphOutlineStatus = 'rendered';
    }
    else if (paintOutlines()) {
        glyphOutlineStatus = 'rendered';
    }
    if (context.inspectGlyphs && font.subtype==='Type3') {
        glyphHits?.forEach((paths,index)=>{
            const bounds=pdfGlyphBounds(paths);
            const position=context.textItems[itemIndex]?.glyphPositions?.[index];
            if (bounds && position) position.outlineBounds=bounds;
        });
    }
    context.textItems[itemIndex] = {
        ...itemAt(context.textItems,itemIndex),
        ...(context.slideObjects && context.renderOps.length===paintIndex+1 ? {paintIndex} : {}),
        glyphOutlineStatus,
        ...(context.inspectGlyphs ? {textPaint:{fillAlpha:context.graphicsState.fillAlpha,
            strokeAlpha:context.graphicsState.strokeAlpha,contributesToClip}} : {}),
        ...(hitGeometry && glyphHits && glyphOutlineStatus==='rendered' && decoded.glyphs.every((glyph,index)=>
            !glyph.text.trim() || glyphHits[index]?.length) ? { glyphHitShapes: glyphHitSpans(decoded.glyphs,glyphHits) } : {}),
    };
    context.traceText?.({ rawText, decoded, textMatrix, textState, font, textOperandIndex, outlines });
    advancePdfTextMatrix(context.textOperationState, decoded.advance, decoded.vertical);
}
function verticalGlyphSelection([a,b,c,d,x,y]: [number, number, number, number, number, number], glyphs: PdfDecodedGlyph[], size: number, ascent: number, descent: number) {
    let position = 0;
    let offset = 0;
    const bounds: { start: number; end: number; points: number[]; }[] = [];
    for (const glyph of glyphs) {
        const [left,origin] = glyph.origin ?? [0,0];
        const high = position + origin + Math.max(0,ascent)*Math.abs(size)/1000;
        const low = position + origin + Math.min(0,descent)*Math.abs(size)/1000;
        const end = offset + glyph.text.length;
        if (end>offset && high>low && glyph.width) {
            const right=left+glyph.width;
            const corners: [number, number][]=[[left,high],[right,high],[right,low],[left,low]];
            const points=corners.flatMap(([u,v])=>[a*u+c*v+x,b*u+d*v+y]);
            bounds.push({start:offset,end,points});
        }
        position+=glyph.advance;
        offset=end;
    }
    return bounds;
}
function glyphHitSpans(glyphs: PdfDecodedGlyph[], hits: import('../pdfTypes.js').PdfGlyphHits) {
    let offset=0;
    return glyphs.flatMap((glyph,index: number)=>{
        const start=offset;
        offset+=glyph.text.length;
        return hits[index] ? [{ start,end:offset,fills:hits[index] }] : [];
    });
}
export function applyPdfTextShowingOperator(context: PdfTextShowingContext, operator: string, operands: PdfValue[]): boolean {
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
        if (isList(array)) {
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

// Positions are in page points. Origin is the painted glyph origin, not
// necessarily the cursor (W2 and DW2 can offset it in both directions).
function pdfGlyphPositions([a,b,c,d,x,y]: [number, number, number, number, number, number],decoded: PdfDecodedTextRun,size: number) {
    const point=(u: number,v: number): [number,number]=>[a*u+c*v+x,b*u+d*v+y];
    let cursor=0;
    return decoded.glyphs.map(glyph=>{
        const [dx,dy]=glyph.origin??[0,0];
        const u=decoded.vertical?0:cursor,v=decoded.vertical?cursor:0;
        cursor+=glyph.advance;
        const end=decoded.vertical?point(0,cursor):point(cursor,0);
        return {origin:point(u+dx,v+dy),baseline:point(u,v),endPoint:end,
            widthEnd:point(u+dx+(glyph.width ?? glyph.advance),v+dy),emTop:point(u+dx,v+dy+size),
            nativeAdvance:glyph.advance};
    });
}
