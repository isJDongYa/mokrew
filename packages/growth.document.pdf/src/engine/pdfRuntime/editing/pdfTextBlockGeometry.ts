import { interpretPdfPage } from '../content/pdfPageInterpreter.js';
import {
    readPdfDocumentContentStreamAst, replacePdfContentStreamAstNodes,
} from '../document/pdfDocumentAst.js';
import type { parsePdfDocumentModel } from '../document/pdfDocumentModel.js';
import { createParsedPdfDocumentFromModel } from '../document/pdfParsedDocument.js';
import type { createPdfFontDefinition } from '../font/pdfFontDefinition.js';
import { decodeAndMeasurePdfText } from '../font/pdfTextRun.js';
import { invertPdfMatrix, multiplyPdfMatrix } from '../geometry/pdfGeometry.js';
import { pdfPageUserSpaceTransform } from '../geometry/pdfPageGeometry.js';
import { pdfDictFromValue } from '../syntax/pdfValueAccessors.js';
import { isPdfName, objectKey } from '../syntax/pdfValues.js';
import { assertPageOwnedContentStream, encodePdfTextForFont, pageContentSources } from './pdfPageTextEditing.js';
import { pdfDict, pdfName } from './pdfSessionMutationValues.js';
import { measurePdfTextBlock } from './pdfTextBlockLayout.js';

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
    width?: number;
    text?: string;
};
type ObservedRun = {
    stream: { objectNumber: number; generationNumber: number };
    operatorIndex: number;
    textOperandIndex: number;
    ctm: Matrix;
    textMatrix: Matrix;
    textState: TextState;
    font: Font;
    decoded: { advance: number; text: string; vertical: boolean };
};
type Run = ObservedRun & { sourceMatrix: Matrix };
type Reflow = { text: string; first: Run; origin: number[]; lineHeight: number; scaleX: number; leadingBlanks: number; trailingBlanks: number };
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
};

const showOperators = new Set(['Tj', 'TJ', "'", '"']);
const positionOperators = new Set(['Tm', 'Td', 'TD', 'T*']);
const textSetup = new Set(['Tf', 'Tc', 'Tw', 'Tz', 'TL', 'Tr', 'Ts']);
const paintSetup = new Set(['g', 'G', 'rg', 'RG', 'k', 'K', 'cs', 'CS', 'sc', 'SC', 'scn', 'SCN', 'gs', 'ri', 'w']);
const markupOperators = new Set(['BMC', 'BDC', 'EMC']);
const widthMarker = 'MokrewTextGeometry';
const measureTolerance = .00001;
const draft = (operator: string, operands: unknown[] = []): Draft => ({ operator, operands });
const close = (left: number, right: number) => Math.abs(left - right) < measureTolerance;
const distance = (x: number, y: number, matrix: number[]): Pair => [
    matrix[0]! * x + matrix[2]! * y, matrix[1]! * x + matrix[3]! * y,
];
function point(x: number, y: number, matrix: number[]): Pair {
    const [dx, dy] = distance(x, y, matrix);
    return [dx + matrix[4]!, dy + matrix[5]!];
}

function geometryMarker(operation: ContentOperation | undefined) {
    const [tag, properties] = operation?.operands ?? [];
    if (operation?.operator === 'DP' && isPdfName(tag) && (tag as ReturnType<typeof pdfName>).value === widthMarker) {
        return pdfDictFromValue(properties)?.entries;
    }
}

function ownedSources(model: Model, page: Page): Source[] {
    const sources = pageContentSources(model, page);
    const counts = new Map<string, number>();
    for (const { key } of sources) counts.set(key, (counts.get(key) ?? 0) + 1);
    return sources.filter(source => {
        if (counts.get(source.key) !== 1 || source.stream.dict.entries.F !== undefined || source.stream.dict.entries.EchoInkOCR === true) return false;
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
    while (before >= 0 && paintSetup.has(nodes[before]!.operator)) before--;
    const marker = nodes[before];
    if (marker?.operator !== 'BDC') return false;
    const typography = pdfDictFromValue(marker.operands[1])?.entries;
    return Array.isArray(typography?.EchoInkTypography) && (typography?.Underline === true || typography?.Strike === true);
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
        && left.sourceMatrix.slice(0, 4).every((value, index) => close(value, right.sourceMatrix[index]!));
}

function blockLines(runs: Run[], marker?: Record<string, unknown>) {
    const first = runs[0]!;
    const [a, b, c, d] = first.sourceMatrix;
    if (![a, d].every(value => Number.isFinite(value) && value! > 0) || !close(b!, 0) || !close(c!, 0)
        || first.textState.fontSize <= 0 || first.textState.horizontalScale <= 0
        || runs.some(run => run.decoded.vertical || !sameLayout(first, run))) return undefined;
    const inverse = invertPdfMatrix(first.sourceMatrix);
    if (!inverse) return undefined;
    const baselines: { y: number; right: number; text: string }[] = [];
    const size = first.textState.fontSize;
    for (const run of runs) {
        const [x, y] = point(run.sourceMatrix[4]!, run.sourceMatrix[5]!, inverse);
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
    const gaps = Array.isArray(storedGaps) && storedGaps.length === baselines.length + 1
        && storedGaps.every(value => typeof value === 'string' && /^[ \n]*$/u.test(value))
        && storedGaps.reduce((length, gap) => length + gap.length, 0) <= 4000 ? storedGaps : undefined;
    const head = gaps?.[0] ?? '', tail = gaps?.at(-1) ?? '';
    const text = baselines.map(({ text }, index) => (gaps?.[index] ?? (index ? ' ' : '')) + text).join('') + tail;
    const storedLeading = gaps ? marker?.LineHeight : undefined;
    const lineHeight = typeof storedLeading === 'number' && Number.isFinite(storedLeading) ? storedLeading
        : breakCount ? (baselines[0]!.y - baselines.at(-1)!.y) / breakCount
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
    return { first, text, origin, lineHeight, scaleX: a!, leadingBlanks, trailingBlanks };
}

function documentBlocks(model: Model, page: Page, observed: ObservedRun[], sources = ownedSources(model, page)): Block[] {
    const inverse = invertPdfMatrix(pdfPageUserSpaceTransform(page) as Matrix);
    if (!inverse) return [];
    const bySource = new Map<string, Map<number, Run[]>>();
    for (const run of observed) {
        const key = objectKey(run.stream.objectNumber, run.stream.generationNumber);
        let locations = bySource.get(key);
        if (!locations) {
            locations = new Map();
            bySource.set(key, locations);
        }
        const runs = locations.get(run.operatorIndex) ?? [];
        const sourceMatrix = multiplyPdfMatrix(inverse, multiplyPdfMatrix(run.ctm, run.textMatrix)) as Matrix;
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
                || !invertPdfMatrix(runs[0]!.ctm)
                || runs.some(run => !run.ctm.every((value, offset) => close(value, runs[0]!.ctm[offset]!)))) continue;
            const bounds = boundsFor(runs);
            if (!bounds.every(Number.isFinite) || bounds[2] <= bounds[0] || bounds[3] <= bounds[1]) continue;
            const marker = body.map(geometryMarker).find(value => value !== undefined);
            const firstShow = runs[0]!.operatorIndex;
            const lastShow = runs.at(-1)!.operatorIndex;
            const styleSafe = !body.some(op => markupOperators.has(op.operator)) && nodes.slice(firstShow + 1, lastShow).every(op =>
                showOperators.has(op.operator) || positionOperators.has(op.operator) || textSetup.has(op.operator) || !!geometryMarker(op));
            const reflow = styleSafe ? blockLines(runs, marker) : undefined;
            const stored = marker?.Width;
            const storedWidth = reflow && typeof stored === 'number' && Number.isFinite(stored) && stored >= 1 ? stored : undefined;
            if (storedWidth !== undefined && reflow) {
                bounds[2] = bounds[0] + storedWidth;
                bounds[3] += reflow.leadingBlanks * reflow.lineHeight * reflow.first.sourceMatrix[3]!;
                bounds[1] -= reflow.trailingBlanks * reflow.lineHeight * reflow.first.sourceMatrix[3]!;
            }
            blocks.push({ source, stream, first: begin, last: index, runs, bounds, reflow, storedWidth,
                text: reflow?.text ?? runs.map(run => run.decoded.text).join(' ') });
        }
    }
    return blocks;
}

export function projectPdfTextBlocks(model: Model, page: Page, observed: ObservedRun[], revision: Revision) {
    return documentBlocks(model, page, observed).map(block => {
        const first = block.runs[0]!;
        const nodeId = block.stream.nodes[first.operatorIndex]!.meta.nodeId;
        let offset = 0;
        const members = block.runs.map(run => {
            const member = { nodeId:block.stream.nodes[run.operatorIndex]!.meta.nodeId, operand:run.textOperandIndex };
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
            canResize: Boolean(block.reflow),
            canEditText: Boolean(block.reflow),
            members,
        };
    });
}

export function validatePdfTextBlockGeometry(command: PdfTextBlockGeometryCommand) {
    if (!Number.isSafeInteger(command.pageNumber) || command.pageNumber < 1
        || !command.target || !Number.isSafeInteger(command.target.streamObjectNumber)
        || !Number.isSafeInteger(command.target.streamGenerationNumber) || !Number.isSafeInteger(command.target.operatorIndex)
        || !Number.isSafeInteger(command.target.textOperandIndex)) throw new TypeError('请选择有效的 PDF 原生文字块。');
    if ([command.dx, command.dy, command.width, command.text].every(value => value === undefined)
        || [command.dx, command.dy].some(value => value !== undefined && (!Number.isFinite(value) || Math.abs(value) > 14400))
        || (command.width !== undefined && (!Number.isFinite(command.width) || command.width < 1 || command.width > 14400))) {
        throw new RangeError('PDF 文字块的尺寸或位移无效。');
    }
    if (command.text !== undefined && (typeof command.text !== 'string' || !command.text.trim() || command.text.length > 4000)) {
        throw new RangeError('请输入不超过 4000 字符且包含可见字符的 PDF 文字。');
    }
}

function spacingBetweenLines(text: string, lines: string[]): string[] {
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

export function planPdfTextBlockGeometry(model: Model, command: PdfTextBlockGeometryCommand, environmentBonds?: unknown) {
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
    const dx = command.dx ?? 0;
    const dy = command.dy ?? 0;
    const text = command.text?.replace(/\r\n?/gu, '\n').replace(/\t/gu, '    ');
    if ((requestedWidth !== undefined || text !== undefined) && !reflow) throw new Error('此文字块的字体或版面无法在保持源式样时重排。');
    const currentWidth = block.storedWidth ?? block.bounds[2] - block.bounds[0];
    const width = requestedWidth ?? currentWidth;
    const resize = !close(width, currentWidth) || (text !== undefined && text !== block.text);
    if (!resize && !dx && !dy) return { objects: [] };
    const pageMatrix = pdfPageUserSpaceTransform(page);
    const inverse = invertPdfMatrix(runs[0]!.ctm)!;
    const [newDx, newDy] = distance(...distance(dx, dy, pageMatrix), inverse);
    const translate = (matrix: number[]) => matrix.map((value, index) => value + (index === 4 ? newDx : index === 5 ? newDy : 0));
    const shifted = (operation: ContentOperation): Draft => ({ ...operation, operands: translate(operation.operands as number[]) });
    const body = stream.nodes.slice(first + 1, last);
    let replacement: Draft[];
    if (!resize) {
        const firstMatrix = body.findIndex(op => op.operator === 'Tm');
        const firstShow = runs[0]!.operatorIndex - first - 1;
        replacement = body.map(op => op.operator === 'Tm' ? shifted(op) : op);
        if (firstMatrix < 0 || firstMatrix > firstShow) replacement.unshift(draft('Tm', translate([1, 0, 0, 1, 0, 0])));
    } else {
        const { first: baseline, origin, scaleX, lineHeight } = reflow!;
        const contents = text ?? reflow!.text;
        const layout = measurePdfTextBlock(baseline.font, baseline.textState,
            { text: contents, width: width / scaleX, height: 14400, lineHeight, indent: 0, align: 'left' });
        if (layout.overflow) {
            throw new Error('这个宽度不足以排下原文字。请扩大文字块。');
        }
        const visible = layout.lines.filter(line => line.codes);
        if (!visible.length || visible.some(line => decodeAndMeasurePdfText(line.codes,baseline.font,baseline.textState).text !== line.text)) {
            throw new Error('当前字体无法保留所输入的原生文字。');
        }
        const gaps = spacingBetweenLines(contents, visible.map(line => line.text));
        const marker = draft('DP', [pdfName(widthMarker), pdfDict({ Width: width, LineHeight: lineHeight, Gaps: gaps })]);
        const oldFirstShow = stream.nodes[baseline.operatorIndex]!;
        const newLines = visible.flatMap(({ x, y, codes }, index) => [
            draft('Tm', translate(multiplyPdfMatrix(origin, [1, 0, 0, 1, x, y]))),
            { ...draft('Tj', [codes]), ...(index === 0 ? { meta: oldFirstShow.meta } : {}) },
        ]);
        replacement = body.flatMap((operation, offset) => {
            const spacing = operation.operator === '"' ? [draft('Tw', [operation.operands[0]]), draft('Tc', [operation.operands[1]])] : [];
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
