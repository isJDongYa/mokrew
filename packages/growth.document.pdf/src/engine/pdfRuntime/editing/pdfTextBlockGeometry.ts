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
import { isMatrix } from '@mokrew/contracts/pdf-values';
import { omitUndefined, itemAt, strings } from '@mokrew/contracts/field-values';
import type { PdfEnvironment } from '../pdfTypes.js';
import { privateValue } from '../privateEntries.js';
import { objectMatrix } from '../geometry/pdfObjectMatrix.js';
import { interpretPdfPage } from '../content/pdfPageInterpreter.js';
import {
    readPdfDocumentContentStreamAst, replacePdfContentStreamAstNodes,
} from '../document/pdfDocumentAst.js';
import type { parsePdfDocumentModel } from '../document/pdfDocumentModel.js';
import { createParsedPdfDocumentFromModel } from '../document/pdfParsedDocument.js';
import type { createPdfFontDefinition } from '../font/pdfFontDefinition.js';
import { decodeAndMeasurePdfText, pdfNativeTextEditRestriction } from '../font/pdfTextRun.js';
import { invertPdfMatrix, multiplyPdfMatrix } from '../geometry/pdfGeometry.js';
import { pdfPageUserSpaceTransform } from '../geometry/pdfPageGeometry.js';
import { pdfDictFromValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfName, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { assertPageOwnedContentStream, encodePdfTextForFont, pageContentSources } from './pdfPageTextEditing.js';
import { pdfDict, pdfName } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import { measurePdfTextBlock, pdfLineBreakUnits } from './pdfTextBlockLayout.js';

type Model = ReturnType<typeof parsePdfDocumentModel>;
type Page = ReturnType<Model['getPages']>[number];
type ContentAst = ReturnType<typeof readPdfDocumentContentStreamAst>;
type ContentOperation = ContentAst['nodes'][number];
type Draft = Parameters<typeof replacePdfContentStreamAstNodes>[1][number];
type Source = ReturnType<typeof pageContentSources>[number];
type Pair = [number, number];
type Box = [number, number, number, number];
type Matrix = [number, number, number, number, number, number];
type Font = ReturnType<typeof createPdfFontDefinition>;
type TextState = { fontName: string; fontSize: number; charSpacing: number; wordSpacing: number;
    horizontalScale: number; textRise: number; renderingMode: number; leading: number };
type Position = { streamObjectNumber: number; streamGenerationNumber: number; operatorIndex: number; textOperandIndex: number };
type Revision = { documentId: string; revision: number };
export type PdfTextBlockGeometryCommand = {
    pageNumber: number;
    target: Position;
    dx?: number;
    dy?: number;
    rotationDelta?: number;
    pageTransform?: number[];
    width?: number;
    height?: number;
    scaleGlyphs?: boolean;
    text?: string;
    runTexts?: string[];
};
type ObservedRun = {
    stream: { objectNumber: number; generationNumber: number };
    operatorIndex: number;
    textOperandIndex: number;
    ctm: Matrix;
    textMatrix: Matrix;
    textState: TextState;
    font: Font;
    decoded: ReturnType<typeof decodeAndMeasurePdfText>;
};
type Run = ObservedRun & { sourceMatrix: Matrix };
type Reflow = { text: string; first: Run; origin: number[]; lineHeight: number; scaleX: number; scaleY:number; rotated:boolean; leadingBlanks: number; trailingBlanks: number };
type Block = {
    source: Source;
    stream: ContentAst;
    first: number;
    last: number;
    runs: Run[];
    bounds: Box;
    text: string;
    reflow?: Reflow;
    storedWidth?: number;
    storedHeight?: number;
    minimumHeight: number;
    mixedInline: boolean;
};

const showOperators = new Set(['Tj', 'TJ', "'", '"']);
const positionOperators = new Set(['Tm', 'Td', 'TD', 'T*']);
const textSetup = new Set(['Tf', 'Tc', 'Tw', 'Tz', 'TL', 'Tr', 'Ts']);
const paintSetup = new Set(['g', 'G', 'rg', 'RG', 'k', 'K', 'cs', 'CS', 'sc', 'SC', 'scn', 'SCN', 'gs', 'ri', 'w']);
const markupOperators = new Set(['BMC', 'BDC', 'EMC']);
const widthMarker = 'MokrewTextGeometry';
const measureTolerance = .00001;
const draft = (operator: string, operands: import('@mokrew/document/pdf/syntax/pdfValues').PdfValue[] = []): Draft => ({ operator, operands });
const close = (left: number, right: number) => Math.abs(left - right) < measureTolerance;
const distance = (x: number, y: number, matrix: number[]): Pair => [
    itemAt(matrix, 0) * x + itemAt(matrix, 2) * y, itemAt(matrix, 1) * x + itemAt(matrix, 3) * y,
];
function point(x: number, y: number, matrix: number[]): Pair {
    const [dx, dy] = distance(x, y, matrix);
    return [dx + itemAt(matrix,4), dy + itemAt(matrix,5)];
}

function geometryMarker(operation: ContentOperation | undefined) {
    const [tag, properties] = operation?.operands ?? [];
    if (operation?.operator === 'DP' && isPdfName(tag) && (tag).value === widthMarker) {
        return pdfDictFromValue(properties)?.entries;
    }
    return undefined;
}

function ownedSources(model: Model, page: Page): Source[] {
    const sources = pageContentSources(model, page);
    const counts = new Map<string, number>();
    for (const { key } of sources) counts.set(key, (counts.get(key) ?? 0) + 1);
    return sources.filter(source => {
        if (counts.get(source.key) !== 1 || source.stream.dict.entries.F !== undefined || privateValue(source.stream.dict.entries, 'MokrewOCR') === true) return false;
        try {
            assertPageOwnedContentStream(model, page, source);
            return true;
        } catch {
            return false;
        }
    });
}

function showCount(operation: ContentOperation) {
    if (!showOperators.has(operation.operator)) return 0;
    const last = operation.operands.at(-1);
    return Array.isArray(last)
        ? last.filter(value => typeof value === 'string' && value.length > 0).length
        : typeof last === 'string' && last.length > 0 ? 1 : 0;
}

function decorated(nodes: ContentAst['nodes'], first: number) {
    let before = first - 1;
    while (before >= 0 && paintSetup.has(itemAt(nodes, before).operator)) before--;
    const marker = nodes[before];
    if (marker?.operator !== 'BDC') return false;
    const typography = pdfDictFromValue(marker.operands[1])?.entries;
    return Array.isArray(privateValue(typography, 'MokrewTypography')) && (typography?.Underline === true || typography?.Strike === true);
}

function boundsFor(runs: Run[]) {
    const corners = runs.flatMap(run => {
        const { sourceMatrix, decoded, textState: { textRise, fontSize } } = run;
        const size = Math.abs(fontSize);
        const x = decoded.vertical ? size : decoded.advance;
        const y = decoded.vertical ? decoded.advance : size * .82;
        const descender = decoded.vertical ? 0 : size * .22;
        return [point(0, textRise - descender, sourceMatrix), point(x, textRise - descender, sourceMatrix),
            point(0, textRise + y, sourceMatrix), point(x, textRise + y, sourceMatrix)];
    });
    const bounds: Box = [Infinity, Infinity, -Infinity, -Infinity];
    for (const [x, y] of corners) {
        bounds[0] = Math.min(bounds[0], x);
        bounds[1] = Math.min(bounds[1], y);
        bounds[2] = Math.max(bounds[2], x);
        bounds[3] = Math.max(bounds[3], y);
    }
    return bounds;
}

function sameLayout(left: Run, right: Run) {
    const a = left.textState, b = right.textState;
    return a.fontName === b.fontName && a.fontSize === b.fontSize && a.charSpacing === b.charSpacing
        && a.wordSpacing === b.wordSpacing && a.horizontalScale === b.horizontalScale && a.textRise === b.textRise
        && a.renderingMode === b.renderingMode
        && left.sourceMatrix.slice(0, 4).every((value, index) => close(value, itemAt(right.sourceMatrix, index)));
}

function blockLines(runs: Run[], marker?: Record<string, unknown>) {
    const first = itemAt(runs, 0);
    const [a, b, c, d] = first.sourceMatrix;
    const scaleX=Math.hypot(a,b),scaleY=Math.hypot(c,d);
    const rotated=!close(b,0)||!close(c,0)||a<=0||d<=0;
    // A frame created by the editor records its line gaps in local text
    // coordinates. Reuse them after rotation, including for a 90-degree turn.
    if (!(scaleX>0&&scaleY>0) || !Number.isFinite(scaleX+scaleY)
        || rotated && (!Array.isArray(marker?.Gaps)||a*d-b*c<=0)
        || first.textState.fontSize <= 0 || first.textState.horizontalScale <= 0
        || runs.some(run => run.decoded.vertical || !sameLayout(first, run))) return undefined;
    const inverse = invertPdfMatrix(first.sourceMatrix);
    if (!inverse) return undefined;
    const baselines: { y: number; right: number; text: string }[] = [];
    const size = first.textState.fontSize;
    for (const run of runs) {
        const [x, y] = point(run.sourceMatrix[4], run.sourceMatrix[5], inverse);
        const current = baselines.at(-1);
        if (current && Math.abs(y - current.y) < .1) {
            const gap = x - current.right;
            if (gap < -size * .45 || gap > size * 1.2) return undefined;
            const wordBreak = gap > size * .2 && !/\s$/u.test(current.text) && !/^\s/u.test(run.decoded.text);
            current.text += (wordBreak ? ' ' : '') + run.decoded.text;
            current.right = x + run.decoded.advance;
        } else {
            if (Math.abs(x) > size * .5 || (current && (y >= current.y || !marker && current.y - y > size * 3))) return undefined;
            baselines.push({ y, right: x + run.decoded.advance, text: run.decoded.text });
        }
    }
    const breakCount = Math.max(0, baselines.length - 1);
    const storedGaps = marker?.Gaps;
    const gaps = strings(storedGaps) && storedGaps.length === baselines.length + 1
        && storedGaps.every(value => /^[ \n]*$/u.test(value))
        && storedGaps.reduce((length, gap) => length + gap.length, 0) <= 4000 ? storedGaps : undefined;
    const head = gaps?.[0] ?? '', tail = gaps?.at(-1) ?? '';
    const text = baselines.map(({ text }, index) => (gaps?.[index] ?? (index ? '\n' : '')) + text).join('') + tail;
    const storedLeading = gaps ? marker?.LineHeight : undefined;
    const lineHeight = typeof storedLeading === 'number' && Number.isFinite(storedLeading) ? storedLeading
        : breakCount ? (itemAt(baselines, 0).y - itemAt(baselines,baselines.length-1).y) / breakCount
            : first.textState.leading > 0 ? first.textState.leading : size * 1.2;
    if (lineHeight < 1 || lineHeight > 720 || !text.trim() || text.length > 4000) return undefined;
    try {
        // CMaps and ligature codes can offer multiple Unicode encodings. Only reflow if all text round-trips.
        for (const paragraph of text.split('\n')) {
            const coded = encodePdfTextForFont(paragraph, first.font);
            if (decodeAndMeasurePdfText(coded, first.font, first.textState).text !== paragraph) return undefined;
        }
    } catch {
        return undefined;
    }
    const leadingBlanks = head.split('\n').length - 1;
    const trailingBlanks = tail.split('\n').length - 1;
    const origin = multiplyPdfMatrix(first.textMatrix, [1, 0, 0, 1, 0, leadingBlanks * lineHeight]);
    return { first, text, origin, lineHeight, scaleX, scaleY, rotated, leadingBlanks, trailingBlanks };
}

function documentBlocks(model: Model, page: Page, observed: ObservedRun[], sources = ownedSources(model, page)): Block[] {
    const inverse = invertPdfMatrix(pdfPageUserSpaceTransform(page));
    if (!inverse) return [];
    const bySource = new Map<string, Map<number, Run[]>>();
    for (const run of observed) {
        const key = objectKey(run.stream.objectNumber, run.stream.generationNumber);
        let locations = bySource.get(key);
        if (!locations) {
            locations = new Map<number, Run[]>();
            bySource.set(key, locations);
        }
        const runs = locations.get(run.operatorIndex) ?? [];
        const sourceMatrix = multiplyPdfMatrix(inverse, multiplyPdfMatrix(run.ctm, run.textMatrix));
        runs.push({ ...run, sourceMatrix });
        locations.set(run.operatorIndex, runs);
    }
    const blocks: Block[] = [];
    for (const source of sources) {
        const locations = bySource.get(source.key);
        if (!locations) continue;
        const stream = readPdfDocumentContentStreamAst(model, source.stream, { ref: source.ref });
        if (stream.opaque) continue;
        const { nodes } = stream;
        let first = -1;
        let valid = true;
        let invalidNesting = 0;
        for (const [index, operation] of nodes.entries()) {
            const { operator } = operation;
            if (operator === 'BT') {
                if (first >= 0) invalidNesting++;
                else { first = index; valid = !operation.operandError; }
                continue;
            }
            if (first < 0) continue;
            if (operator === 'ET' && invalidNesting) { invalidNesting--; valid = false; continue; }
            if (operator !== 'ET') {
                valid &&= !operation.operandError && (positionOperators.has(operator) || textSetup.has(operator)
                    || showOperators.has(operator) || paintSetup.has(operator) || markupOperators.has(operator) || !!geometryMarker(operation));
                continue;
            }
            const begin = first;
            first = -1;
            if (!valid || operation.operandError || decorated(nodes, begin)) continue;
            const body = nodes.slice(begin + 1, index);
            const expected = body.reduce((total, op) => total + showCount(op), 0);
            if (!expected || expected > 4000) continue;
            const runs = body.flatMap((_op, offset) => locations.get(begin + 1 + offset) ?? []);
            if (runs.length !== expected || !runs.some(run => run.decoded.text.trim())
                || runs.some(run => run.textState.renderingMode < 0 || run.textState.renderingMode > 2)
                || !invertPdfMatrix(itemAt(runs, 0).ctm)
                || runs.some(run => !run.ctm.every((value, offset) => close(value, itemAt(itemAt(runs,0).ctm,offset))))) continue;
            const bounds = boundsFor(runs);
            if (!bounds.every(Number.isFinite) || bounds[2] <= bounds[0] || bounds[3] <= bounds[1]) continue;
            const marker = body.map(geometryMarker).find(value => value !== undefined);
            const firstShow = itemAt(runs, 0).operatorIndex;
            const lastShow = itemAt(runs,runs.length-1).operatorIndex;
            const textSafe = runs.every(run => !pdfNativeTextEditRestriction(run.font,run.decoded,run.textState.renderingMode));
            const styleSafe = textSafe && !body.some(op => markupOperators.has(op.operator)) && nodes.slice(firstShow + 1, lastShow).every(op =>
                showOperators.has(op.operator) || positionOperators.has(op.operator) || textSetup.has(op.operator) || !!geometryMarker(op));
            const reflow = styleSafe && marker?.Mixed !== true ? blockLines(runs, marker) : undefined;
            const gaps = marker?.Gaps;
            const marked = marker?.Mixed === true && Array.isArray(gaps) && gaps.length === runs.length + 1
                && gaps.every(gap => typeof gap === 'string' && /^[ \n]*$/u.test(gap))
                && gaps.join('').length <= 4000;
            const mixedInline = textSafe && !reflow && (marked || runs.length > 1) && runs.every(run =>
                close(run.sourceMatrix[1], 0) && close(run.sourceMatrix[2], 0) && !run.decoded.vertical
                && run.sourceMatrix[0] > 0 && run.sourceMatrix[3] > 0 && run.textState.fontSize > 0
                && run.textState.horizontalScale > 0 && run.sourceMatrix.slice(0,4).every((v,i)=>close(v,itemAt(itemAt(runs,0).sourceMatrix,i))))
                && !body.some(op => markupOperators.has(op.operator))
                && nodes.slice(firstShow + 1, lastShow + 1).every(op =>
                    op.operator === 'Tj' || op.operator === 'TJ' || marked && op.operator === 'Tm'
                    || textSetup.has(op.operator) || paintSetup.has(op.operator));
            const mixedText = mixedInline && marked
                ? runs.map((run,i)=>gaps[i]+run.decoded.text).join('')+gaps.at(-1) : undefined;
            const stored = marker?.Width;
            const storedWidth = (reflow || mixedInline) && typeof stored === 'number' && Number.isFinite(stored) && stored >= 1 ? stored : undefined;
            const height = marker?.Height;
            const storedHeight = (reflow || mixedInline) && typeof height === 'number' && Number.isFinite(height) && height >= 1 ? height : undefined;
            const blankSpace=reflow ? (reflow.leadingBlanks+reflow.trailingBlanks)*reflow.lineHeight*reflow.scaleY : 0;
            let minimumHeight=bounds[3]-bounds[1]+blankSpace;
            if(reflow?.rotated){
                const {first,scaleX,scaleY,leadingBlanks,lineHeight}=reflow;
                const m=first.sourceMatrix;
                const inv=invertPdfMatrix(m);
                if(!inv)continue;
                const ys=runs.map(r=>point(r.sourceMatrix[4],r.sourceMatrix[5],inv)[1]);
                const size=first.textState.fontSize;
                minimumHeight=(Math.max(...ys)-Math.min(...ys)+size*1.04)*scaleY+blankSpace;
                const top=first.textState.textRise+size*.82+leadingBlanks*lineHeight;
                const bottom=top-(storedHeight??minimumHeight)/scaleY;
                const right=storedWidth!==undefined?storedWidth/scaleX:Math.max(...runs.map(r=>r.decoded.advance));
                for(const x of [0,right])for(const y of [top,bottom]){
                    const [u,v]=point(x,y,m);
                    bounds[0]=Math.min(bounds[0],u);bounds[1]=Math.min(bounds[1],v);
                    bounds[2]=Math.max(bounds[2],u);bounds[3]=Math.max(bounds[3],v);
                }
            } else if ((reflow || mixedInline) && (storedWidth !== undefined || storedHeight !== undefined)) {
                if (storedWidth !== undefined) bounds[2] = bounds[0] + storedWidth;
                if (reflow) bounds[3] += reflow.leadingBlanks * reflow.lineHeight * reflow.first.sourceMatrix[3];
                if (reflow) bounds[1] -= reflow.trailingBlanks * reflow.lineHeight * reflow.first.sourceMatrix[3];
                if (storedHeight !== undefined) bounds[1] = bounds[3] - storedHeight;
            }
            blocks.push(omitUndefined({ source, stream, first: begin, last: index, runs, bounds, reflow, storedWidth, storedHeight, minimumHeight, mixedInline,
                text: reflow?.text ?? mixedText ?? runs.map(run => run.decoded.text).join(mixedInline ? '' : ' ') }));
        }
    }
    return blocks;
}

export function projectPdfTextBlocks(model: Model, page: Page, observed: ObservedRun[], revision: Revision) {
    return documentBlocks(model, page, observed).map(block => {
        const first = itemAt(block.runs, 0);
        const nodeId = itemAt(block.stream.nodes,first.operatorIndex).meta.nodeId;
        // A single TJ can position every glyph independently. Replacing the
        // whole line would lose the original advances of unselected letters.
        const preserveGlyphPositions = block.reflow && block.storedWidth===undefined &&
            block.runs.length>1 && itemAt(block.stream.nodes,first.operatorIndex).operator==='TJ' &&
            block.runs.every(run=>run.operatorIndex===first.operatorIndex && !run.decoded.vertical &&
                run.decoded.glyphs.length===1 && run.decoded.text.length>0) &&
            block.runs.map(run=>run.decoded.text).join('')===block.text;
        let offset = 0;
        const members = block.runs.map(run => {
            const member = { nodeId:itemAt(block.stream.nodes,run.operatorIndex).meta.nodeId, operand:run.textOperandIndex };
            const start = block.text.indexOf(run.decoded.text, offset);
            if (start < 0) return member;
            offset = start + run.decoded.text.length;
            return { ...member, start, end:offset };
        });
        return {
            id: nodeId,
            target: { ...revision, nodeId, streamObjectNumber: block.source.ref.objectNumber,
                streamGenerationNumber: block.source.ref.generationNumber, operatorIndex: first.operatorIndex,
                textOperandIndex: first.textOperandIndex },
            text: block.text,
            bounds: block.bounds,
            canMove: true,
            canRotate: block.runs.every(run=>!run.decoded.vertical),
            rotation: Math.atan2(first.sourceMatrix[1],first.sourceMatrix[0])*180/Math.PI,
            canResize: Boolean(block.reflow || block.mixedInline),
            canEditText: Boolean(block.reflow),
            ...(block.storedWidth !== undefined ? { hasExplicitWidth: true } : {}),
            ...(block.storedHeight !== undefined ? { hasExplicitHeight: true } : {}),
            ...(block.reflow ? { lineHeight:block.reflow.lineHeight*block.reflow.scaleY, minimumHeight:block.minimumHeight } : {}),
            ...(block.mixedInline ? { canEditInlineRanges: true,minimumHeight:block.minimumHeight } : {}),
            ...(preserveGlyphPositions ? {canEditInlineRanges:true,preserveGlyphPositions:true} : {}),
            members,
        };
    });
}

export function validatePdfTextBlockGeometry(command: PdfTextBlockGeometryCommand) {
    if (!Number.isSafeInteger(command.pageNumber) || command.pageNumber < 1
        || !command.target || !Number.isSafeInteger(command.target.streamObjectNumber)
        || !Number.isSafeInteger(command.target.streamGenerationNumber) || !Number.isSafeInteger(command.target.operatorIndex)
        || !Number.isSafeInteger(command.target.textOperandIndex)) throw new TypeError('请选择有效的 PDF 原生文字块。');
    if (command.pageTransform!==undefined) {
        objectMatrix(command.pageTransform);
        if ([command.dx,command.dy,command.rotationDelta,command.width,command.height,command.text,command.runTexts,command.scaleGlyphs].some(x=>x!==undefined))
            throw new Error('文字块矩阵变换与重排必须分开提交。');
        return;
    }
    if ([command.dx, command.dy, command.width, command.height, command.text, command.rotationDelta].every(value => value === undefined)
        || [command.dx, command.dy].some(value => value !== undefined && (!Number.isFinite(value) || Math.abs(value) > 14400))
        || (command.rotationDelta !== undefined && (!Number.isFinite(command.rotationDelta) || Math.abs(command.rotationDelta)>360))
        || [command.width,command.height].some(value=>value!==undefined && (!Number.isFinite(value) || value<1 || value>14400))
        || (command.scaleGlyphs!==undefined && typeof command.scaleGlyphs!=='boolean')
        || command.scaleGlyphs && (command.text!==undefined || command.width===undefined && command.height===undefined)) {
        throw new RangeError('PDF 文字块的尺寸或位移无效。');
    }
    if (command.runTexts !== undefined && (!Array.isArray(command.runTexts) || command.runTexts.length > 4000
        || command.runTexts.some(part=>typeof part !== 'string') || command.runTexts.join('') !== command.text)) {
        throw new Error('文字样式范围与当前内容不一致。');
    }
    if (command.text !== undefined && (typeof command.text !== 'string' || !command.text.trim() || command.text.length > 4000)) {
        throw new RangeError('请输入不超过 4000 字符且包含可见字符的 PDF 文字。');
    }
}

export function spacingBetweenLines(text: string, lines: string[]): string[] {
    let offset = 0;
    const gaps: string[] = [];
    for (const line of lines) {
        const start = text.indexOf(line, offset);
        if (start < offset) throw new Error('文字无法使用原生行边界重排。');
        gaps.push(text.slice(offset, start));
        offset = start + line.length;
    }
    gaps.push(text.slice(offset));
    if (gaps.some(gap => !/^[ \n]*$/u.test(gap))) throw new Error('无法在保留全文时重排此文字块。');
    return gaps;
}

// Each show operator stays under its original font, paint and text-state operators.
// Line breaks are layout information, never encoded as glyphs in a PDF string.
function reflowMixedText(block: Block, command: PdfTextBlockGeometryCommand, width: number, height: number | undefined,
    transform: (matrix:number[])=>number[]): Draft[] {
    const { runs, first, last, stream } = block;
    const baseline = itemAt(runs, 0);
    const contents = (command.text ?? block.text).replace(/\r\n?/gu,'\n').replace(/\t/gu,'    ');
    const original = runs.map(run=>run.decoded.text);
    const gaps = spacingBetweenLines(block.text,original);
    const pieces = command.runTexts ?? original.map((part,i)=>gaps[i]+part+(i===runs.length-1 ? gaps.at(-1) : ''));
    if (pieces.length !== runs.length || pieces.join('').replace(/\r\n?/gu,'\n').replace(/\t/gu,'    ') !== contents) {
        throw new Error('请重新选择当前修订的文字样式范围。');
    }
    const size = Math.max(...runs.map(run=>run.textState.fontSize));
    // A superscript and a subscript can extend beyond the largest em in the
    // line. Account for both extrema when reserving the next baseline.
    const top=Math.max(...runs.map(r=>r.textState.textRise+.82*r.textState.fontSize));
    const bottom=Math.min(...runs.map(r=>r.textState.textRise-.22*r.textState.fontSize));
    const occupied=top-bottom;
    const leading = Math.max(size*1.2,occupied+size*.16);
    const [sx,,,sy] = baseline.sourceMatrix;
    const start = (itemAt(gaps, 0).split('\n').length-1)*leading;
    const displayed: string[] = [];
    const body: Draft[] = [];
    let x=0, line=0, next=0;
    for (let index=first+1;index<last;index++) {
        const op=itemAt(stream.nodes, index);
        if (positionOperators.has(op.operator) || geometryMarker(op)) continue;
        if (!showOperators.has(op.operator)) { body.push(op); continue; }
        let keepId=true;
        while (runs[next]?.operatorIndex===index) {
            const run=itemAt(runs, next);
            const piece=itemAt(pieces,next++).replace(/\r\n?/gu,'\n').replace(/\t/gu,'    ');
            const measure=(text:string)=>{
                const codes=encodePdfTextForFont(text,run.font);
                const metrics=decodeAndMeasurePdfText(codes,run.font,run.textState);
                if(metrics.text!==text) throw new Error('当前字体无法保留所输入的原生文字。');
                return { codes, advance:metrics.advance };
            };
            const put=(part:string)=>{
                if (!part) return;
                const {codes,advance}=measure(part);
                body.push(draft('Tm',transform(multiplyPdfMatrix(baseline.textMatrix,[1,0,0,1,x,start-line*leading]))),
                    {...draft('Tj',[codes]),...(keepId ? {meta:op.meta}: {})});
                keepId=false;
                displayed.push(part);
                x+=advance;
            };
            let part='',pending=0;
            for (const token of pdfLineBreakUnits(piece)) {
                if (token==='\n') {
                    put(part); part=''; pending=0; line++; x=0; continue;
                }
                const {advance}=measure(token);
                if (advance*sx>width+.01) throw new Error('不可拆分的文字超出了当前框的宽度。请扩大文字框。');
                if ((x+pending+advance)*sx>width+.01) {
                    put(part); part=''; pending=0; line++; x=0;
                }
                part+=token;
                pending+=advance;
            }
            put(part);
        }
    }
    if (next!==runs.length || !displayed.length || displayed.length>4000
        || (line*leading+occupied)*sy>(height ?? 14400)+.01) {
        throw new Error('文字超出了当前框的高度。请扩大文字框、减小字号或取消。');
    }
    body.unshift(draft('DP',[pdfName(widthMarker),pdfDict({Mixed:true, Width:width, LineHeight:leading,
        Gaps:spacingBetweenLines(contents,displayed), ...(height!==undefined ? {Height:height}: {})})]));
    return body;
}

export function editableTextBlocks(model:Model,page:Page,revision:Revision,environmentBonds?:PdfEnvironment) {
    const observed:ObservedRun[]=[];
    interpretPdfPage('text-block.pdf',createParsedPdfDocumentFromModel(model),page,undefined,environmentBonds,
        undefined,undefined,undefined,(run:ObservedRun)=>observed.push(run));
    return projectPdfTextBlocks(model,page,observed,revision);
}

export function planPdfTextBlockGeometry(model: Model, command: PdfTextBlockGeometryCommand, environmentBonds?: PdfEnvironment) {
    validatePdfTextBlockGeometry(command);
    const page = model.getPages()[command.pageNumber - 1];
    if (!page) throw new RangeError('请选择现有 PDF 页面。');
    const target = command.target;
    const key = objectKey(target.streamObjectNumber, target.streamGenerationNumber);
    const sources = ownedSources(model, page).filter(source => source.key === key);
    if (!sources.length) throw new Error('此原生文字流无法安全调整。');
    const observed: ObservedRun[] = [];
    interpretPdfPage('text-block.pdf', createParsedPdfDocumentFromModel(model), page, undefined, environmentBonds,
        undefined, undefined, undefined, (run: ObservedRun) => {
            if (objectKey(run.stream.objectNumber, run.stream.generationNumber) === key) observed.push(run);
        });
    const block = documentBlocks(model, page, observed, sources).find(({ runs: [first] }) =>
        first?.operatorIndex === target.operatorIndex && first.textOperandIndex === target.textOperandIndex);
    if (!block) throw new Error('此文字块已变化或含有不能独立移动的内容。');
    const { stream, source, first, last, runs, reflow } = block;
    const requestedWidth = command.width;
    const requestedHeight = command.height;
    const dx = command.dx ?? 0;
    const dy = command.dy ?? 0;
    const rotation = (command.rotationDelta ?? 0)%360;
    if (rotation && runs.some(run=>run.decoded.vertical)) throw new Error('竖排文字块的原生旋转暂不可用。');
    const text = command.text?.replace(/\r\n?/gu, '\n').replace(/\t/gu, '    ');
    if ((requestedWidth !== undefined || requestedHeight !== undefined || text !== undefined) && !reflow && !block.mixedInline) {
        throw new Error('此文字块无法在保留原有字体和版面的条件下重排或调整尺寸。');
    }
    const currentWidth = block.storedWidth ?? block.bounds[2] - block.bounds[0];
    const currentHeight = block.storedHeight ?? block.bounds[3] - block.bounds[1];
    const width = requestedWidth ?? currentWidth;
    const height = requestedHeight ?? currentHeight;
    const widthChanged=!close(width,currentWidth);
    const dimensionsChanged = widthChanged || !close(height,currentHeight);
    const glyphScaling = command.scaleGlyphs===true && dimensionsChanged;
    const heightOnly = !glyphScaling && dimensionsChanged && !widthChanged && text===undefined;
    const resize = !glyphScaling && !heightOnly && (dimensionsChanged || text!==undefined && text!==block.text);
    if (!resize && !heightOnly && !glyphScaling && !dx && !dy && !rotation && !command.pageTransform) return { objects: [] };
    if (heightOnly && height+.01<block.minimumHeight) {
        throw new Error('文字超出了当前框的高度。请扩大文字框、减小字号或取消。');
    }
    const pageMatrix = pdfPageUserSpaceTransform(page);
    const inverse = invertPdfMatrix(itemAt(runs, 0).ctm);
    if (!inverse) throw new Error('文字块变换矩阵不可逆。');
    const [newDx, newDy] = distance(...distance(dx, dy, pageMatrix), inverse);
    const [left,bottom,right,top]=block.bounds;
    const scaleX=glyphScaling ? width/currentWidth : 1;
    const scaleY=glyphScaling ? height/currentHeight : 1;
    const scale:Matrix=[scaleX,0,0,scaleY,left*(1-scaleX),top*(1-scaleY)];
    let pageTransform:number[]=command.pageTransform ?? scale;
    if (rotation) {
        const x=(left+right)/2,y=(bottom+top)/2;
        const radians=rotation*Math.PI/180;
        const c=Math.cos(radians),s=Math.sin(radians);
        const turn:Matrix=[c,s,-s,c,x-x*c+y*s,y-x*s-y*c];
        pageTransform=multiplyPdfMatrix(turn,scale);
    }
    let localTransform: number[] | undefined;
    if (glyphScaling || rotation || command.pageTransform) {
        const pageInverse=invertPdfMatrix(pageMatrix);
        if(!pageInverse)throw new Error('页面变换矩阵不可逆。');
        const textToPage=multiplyPdfMatrix(pageInverse,itemAt(runs, 0).ctm);
        const pageToText=invertPdfMatrix(textToPage);
        if(!pageToText)throw new Error('文字变换矩阵不可逆。');
        localTransform=multiplyPdfMatrix(pageToText,multiplyPdfMatrix(pageTransform,textToPage));
    }
    const transform = (matrix: number[]) => {
        const result=localTransform ? multiplyPdfMatrix(localTransform,matrix) : [...matrix];
        result[4]=itemAt(result,4)+newDx;
        result[5]=itemAt(result,5)+newDy;
        return result;
    };
    const shifted = (operation: ContentOperation): Draft => {
        if(!isMatrix(operation.operands)) throw new Error('文字矩阵需要六个坐标。');
        return { ...operation, operands: transform(operation.operands) };
    };
    const body = stream.nodes.slice(first + 1, last);
    let replacement: Draft[];
    if (!resize) {
        const firstMatrix = body.findIndex(op => op.operator === 'Tm');
        const firstShow = itemAt(runs, 0).operatorIndex - first - 1;
        let updatedMarker=false;
        replacement = body.map(op => {
            if (op.operator==='Tm') return shifted(op);
            const marker=(glyphScaling || heightOnly) && geometryMarker(op);
            if (!marker) return op;
            updatedMarker=true;
            return draft('DP',[pdfName(widthMarker),pdfDict({...marker,
                ...(block.storedWidth!==undefined ? {Width:width} : {}),
                ...(heightOnly || block.storedHeight!==undefined ? {Height:height} : {})})]);
        });
        if (heightOnly && !updatedMarker) replacement.splice(firstShow,0,draft('DP',[pdfName(widthMarker),pdfDict({Height:height})]));
        if (firstMatrix < 0 || firstMatrix > firstShow) replacement.unshift(draft('Tm', transform([1, 0, 0, 1, 0, 0])));
    } else if (block.mixedInline) {
        replacement = reflowMixedText(block, command, width, requestedHeight ?? block.storedHeight, transform);
    } else {
        if(!reflow)throw new Error('无法重新排版当前文字块。');
        const { first: baseline, origin, scaleX,scaleY, lineHeight } = reflow;
        const contents = text ?? reflow.text;
        const explicitHeight=requestedHeight ?? block.storedHeight;
        const capacity=explicitHeight===undefined ? 14400 : Math.max(1,Math.min(14400,explicitHeight/scaleY));
        const layout = measurePdfTextBlock(baseline.font, baseline.textState,
            { text: contents, width: Math.max(1,width / scaleX), height: capacity, lineHeight, indent: 0, align: 'left' });
        if (layout.overflow || layout.usedWidth*scaleX>width+.01 || explicitHeight!==undefined
            && (layout.usedHeight+baseline.textState.fontSize*.04)*scaleY>explicitHeight+.01) {
            throw new Error('文字超出了当前框的尺寸。请扩大文字框、减小字号或取消。');
        }
        const visible = layout.lines.filter(line => line.codes);
        if (!visible.length || visible.some(line => decodeAndMeasurePdfText(line.codes,baseline.font,baseline.textState).text !== line.text)) {
            throw new Error('当前字体无法保留所输入的原生文字。');
        }
        const gaps = spacingBetweenLines(contents, visible.map(line => line.text));
        const marker = draft('DP', [pdfName(widthMarker), pdfDict({ Width: width, LineHeight: lineHeight, Gaps: gaps,
            ...(explicitHeight!==undefined ? {Height:explicitHeight} : {}) })]);
        const oldFirstShow = itemAt(stream.nodes, baseline.operatorIndex);
        const newLines = visible.flatMap(({ x, y, codes }, index) => [
            draft('Tm', transform(multiplyPdfMatrix(origin, [1, 0, 0, 1, x, y]))),
            { ...draft('Tj', [codes]), ...(index === 0 ? { meta: oldFirstShow.meta } : {}) },
        ]);
        replacement = body.flatMap((operation, offset) => {
            const spacing:Draft[]=[];
            if (operation.operator === '"') {
                const [word,character]=operation.operands;
                if (typeof word!=='number' || typeof character!=='number') throw new Error('无效的原生文字间距。');
                spacing.push(draft('Tw', [word]), draft('Tc', [character]));
            }
            if (first + 1 + offset === baseline.operatorIndex) return [...spacing, marker, ...newLines];
            if (spacing.length) return spacing;
            if (operation.operator === 'TD') return [{ ...operation, operator: 'TL', operands: [-Number(operation.operands[1])] }];
            if (showOperators.has(operation.operator) || positionOperators.has(operation.operator) || geometryMarker(operation)) return [];
            return [operation];
        });
    }
    const nodes: Draft[] = [...stream.nodes];
    nodes.splice(first + 1, body.length, ...replacement);
    return { objects: [], contentStreams: [{ ref: source.ref, ast: replacePdfContentStreamAstNodes(stream, nodes) }] };
}
