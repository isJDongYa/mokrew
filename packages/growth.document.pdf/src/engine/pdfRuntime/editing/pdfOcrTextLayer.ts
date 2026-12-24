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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import { pdfPageAt } from '@mokrew/document/pdf/document/pdfPageTree';
import type { PdfMatrix } from '../pdfTypes.js';
import type { OcrLine } from '@mokrew/document/canvas/image-recognition';
import type { ContentAst } from '../document/pdfDocumentContentAst.js';
import type { PdfPageModel, PdfRefValue, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { privateValue } from '../privateEntries.js';
import { pdfPageToUserTransform, pdfPageViewportSize } from '../geometry/pdfPageGeometry.js';
import { isPdfName, isPdfDict, isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { decodePdfTextString, encodePdfTextStringHex } from '@mokrew/document/pdf/syntax/pdfTextString';
import { createPdfAuthoredContentStreamAst } from '../document/pdfDocumentAst.js';
import { maxPdfObjectNumber, pdfDict as dict, pdfName as name, pdfRef as ref, pdfStream as stream } from '@mokrew/document/pdf/syntax/pdfObjectValues';

const ascii = (text: string) => Buffer.from(text, 'ascii');
type Box = OcrLine['rect'];
type Color = [number, number, number];
type Recognition = {
    channel: 'agent' | 'editor'; revision: number; pageRevision: number; line: number;
    input: string; languages: string; reviewed: number; confirmed: boolean;
};
type Run = Pick<OcrLine,'rect'|'text'|'confidence'> & {
    background?: Color; color?: Color; cover?: Box; corrected?: boolean; recognition?: Recognition;
    lineId?: number; confirmed?: boolean;
};
type OcrPage = { pageNumber: number; region?: Box; runs: Run[]; candidateId?: string };
type Plan = OcrPage & { page: PdfPageModel; target?: PdfRefValue; matrix?: PdfMatrix };
export type LayerRequest = { pages: OcrPage[] };
export type BlockRequest = { pageNumber: number; text: string; blockRef: string };
export type Glyphs = { glyphs: ReturnType<typeof import('../font/pdfSystemGlyphs.js').pdfSystemGlyphs> };
type Glyph = Glyphs['glyphs'][string];
type PreparedGlyph = Glyph & { bounds: Box };
type OcrCommand =
    | ({kind:'pdf.editOcrBlock'} & BlockRequest & Glyphs)
    | ({kind:'pdf.writeOcrEditableBlocks'} & LayerRequest & Glyphs)
    | ({kind:'pdf.writeOcrTextLayer'} & LayerRequest);

const operation = (operator: string, operands: PdfValue[] = []) => ({ operator, operands });
const finite = (value: unknown): value is number => typeof value === 'number' && Number.isFinite(value);
const matrixValues = (value: unknown): value is PdfMatrix => isList(value) && value.length===6 && value.every(finite);
const fourNumbers = (box: unknown): box is Box => isList(box) && box.length===4 && box.every(finite);
const validBox = (box: unknown): box is Box => fourNumbers(box) && box[2]>box[0] && box[3]>box[1];
const intersects = (a: Box, b: Box) => a[0]<b[2] && a[2]>b[0] && a[1]<b[3] && a[3]>b[1];
const validCover = (cover: PdfValue | undefined, rect: Box, region?: Box): cover is Box => validBox(cover) && cover.every((value,i)=>{
    const sign=i<2?-1:1;
    const padding=(value-(rect[i]??NaN))*sign;
    return padding>=0 && padding<=2.001 && (!region || sign*(value-(region[i]??NaN))<=.001);
});

export function transformPdfOcrBox(box: number[], matrix: number[]): Box {
    if (!fourNumbers(box) || !matrixValues(matrix)) throw new RangeError('Invalid PDF OCR coordinate transform');
    const [a,b,c,d,e,f] = matrix;
    const corners: [number,number][] = [[box[0], box[1]], [box[0], box[3]], [box[2], box[1]], [box[2], box[3]]];
    const xs = corners.map(([x,y]) => a*x+c*y+e);
    const ys = corners.map(([x,y]) => b*x+d*y+f);
    return [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)];
}
function record(value: unknown): value is Record<string, unknown> {
    return !!value && typeof value==='object' && !isList(value);
}
function recognized(value: unknown): value is Recognition {
    return record(value) && (value.channel==='agent'||value.channel==='editor') && finite(value.revision)
        && finite(value.pageRevision) && finite(value.line) && typeof value.input==='string'
        && typeof value.languages==='string' && finite(value.reviewed) && typeof value.confirmed==='boolean';
}
function ocrRun(value: unknown): value is Run {
    return record(value) && validBox(value.rect) && validText(value.text) && finite(value.confidence)
        && (value.cover===undefined||validBox(value.cover)) && (value.corrected===undefined||typeof value.corrected==='boolean')
        && (value.color===undefined||validColor(value.color)) && (value.background===undefined||validColor(value.background))
        && (value.lineId===undefined||finite(value.lineId)) && (value.confirmed===undefined||typeof value.confirmed==='boolean')
        && (value.recognition===undefined||recognized(value.recognition));
}

export function planPdfOcrLayers(model: PdfDocumentModel, command: LayerRequest): Plan[] {
    return planPdfOcrPages(model,command.pages);
}

// The preview request arrives before a typed edit command has been constructed.
export function planPdfOcrPages(model: PdfDocumentModel, input: unknown): Plan[] {
    if (!isList(input) || !input.length || input.length > 200) {
        throw new RangeError('A searchable text layer requires up to 200 recognized PDF pages');
    }
    const pages = model.getPages();
    const seen = new Set<number>();
    let total = 0;
    return input.map((pageInput: unknown) => {
        if(!record(pageInput) || !finite(pageInput.pageNumber)
            || (pageInput.candidateId!==undefined && typeof pageInput.candidateId!=='string')) {
            throw new RangeError('Invalid or repeated PDF OCR page');
        }
        const { pageNumber, region, runs, candidateId } = pageInput;
        if (!Number.isSafeInteger(pageNumber) || seen.has(pageNumber) || !pages[pageNumber-1]?.pageRef) {
            throw new RangeError('Invalid or repeated PDF OCR page');
        }
        seen.add(pageNumber);
        const page = pdfPageAt(pages, pageNumber);
        const { width, height } = pdfPageViewportSize(page);
        const fits = (box: unknown): box is Box => validBox(box) && box[0] >= -.001 && box[1] >= -.001 && box[2] <= width+.001 && box[3] <= height+.001;
        if (region !== undefined && !fits(region)) throw new RangeError('PDF OCR selection is outside the page');
        if (!isList(runs) || !runs.length || runs.length > 1500) throw new RangeError('PDF OCR has no usable lines or exceeds the page limit');
        if (!runs.every(ocrRun)) throw new RangeError('Invalid PDF OCR line, confidence or geometry');
        for (const run of runs) {
            if (!fits(run.rect) || region && (run.rect[0]<region[0]-.001 || run.rect[1]<region[1]-.001
                || run.rect[2]>region[2]+.001 || run.rect[3]>region[3]+.001)
                || run.cover!==undefined && (!fits(run.cover) || !validCover(run.cover,run.rect,region))
                || (total += run.text.length) > 300_000
                || run.confidence < 0 || run.confidence > 1) {
                throw new RangeError('Invalid PDF OCR line, confidence or geometry');
            }
            encodePdfTextStringHex(run.text);
        }
        return { page, pageNumber, ...(region !== undefined && { region }), runs, ...(candidateId===undefined?{}:{candidateId}) };
    });
}

function validText(value: unknown): value is string {
    return typeof value === 'string' && value.length <= 1024 && Boolean(value.trim()) && !/[\x00-\x1f\x7f]/u.test(value);
}

const pathOperands = { m: 2, l: 2, c: 6, h: 0 };
const validColor = (value: unknown): value is Color => isList(value) && value.length===3
    && value.every((channel: unknown)=>finite(channel) && channel>=0 && channel<=1);
const editableBlock = (entries: Record<string, PdfValue>) => privateValue(entries, 'MokrewOCR') === true && typeof privateValue(entries, 'MokrewOCRText') === 'string';
const contentsOf = (model: PdfDocumentModel, page: PdfPageModel) => {
    const current = page.dict.entries.Contents;
    const resolved = model.resolve(current);
    return isList(resolved) ? resolved : current === undefined ? [] : [current];
};

export function readPdfEditableOcrBlock(streamValue: PdfStreamValue, source: PdfRefValue | undefined) {
    const entries = streamValue.dict.entries;
    if (!isPdfRef(source) || !editableBlock(entries)) return undefined;
    return { ref: source.objectNumber + ':' + source.generationNumber, text: decodePdfTextString(privateValue(entries, 'MokrewOCRText')) };
}

export function planPdfOcrBlockEdit(model: PdfDocumentModel, command: BlockRequest): Plan {
    const { pageNumber, blockRef, text } = command;
    const page = Number.isSafeInteger(pageNumber) && model.getPages()[pageNumber-1];
    const targets = page && typeof blockRef === 'string' && contentsOf(model, page)
        .filter((value): value is PdfRefValue => isPdfRef(value) && value.objectNumber + ':' + value.generationNumber === blockRef);
    const target = targets && targets.length === 1 ? targets[0] : undefined;
    const source = target && model.resolve(target);
    if (!page || !target || !isPdfStream(source) || !editableBlock(source.dict.entries)) throw new Error('Choose an editable OCR block on this page');
    if (!validText(text)) throw new RangeError('An editable OCR line must contain 1–1024 characters without line breaks');
    encodePdfTextStringHex(text);
    const read = (key: string) => privateValue(source.dict.entries, key);
    const rect = read('MokrewOCRBox');
    const cover = read('MokrewOCRCover') ?? rect;
    const matrix = read('MokrewOCRMatrix');
    const background = read('MokrewOCRBackground');
    const color = read('MokrewOCRColor');
    const confidence = read('MokrewOCRConfidence');
    if (!validBox(rect) || !matrixValues(matrix)
        || !validColor(background) || !validColor(color) || !finite(confidence)) throw new Error('Invalid editable OCR block geometry');

    if (!validCover(cover,rect)) throw new Error('Invalid editable OCR cover');
    return { page, pageNumber, target, matrix, runs: [{ rect, text, confidence, background, color, cover }] };
}

function validOutline(segment: unknown): segment is Glyph['path'][number] {
    if (!isList(segment)) return false;
    const values: readonly unknown[] = segment;
    const [op, ...args] = values;
    return (op==='m'||op==='l'||op==='c'||op==='h') && args.length===pathOperands[op]
        && args.every(value=>finite(value) && Math.abs(value)<=5000);
}
function validateEditableGlyphs(plan: Plan[], source: Glyphs['glyphs']) {
    const glyphs = new Map<string,PreparedGlyph>();
    let segments = 0;
    for (const { runs } of plan) for (const run of runs) {
        if (!validColor(run.background) || !validColor(run.color)) throw new RangeError('Editable OCR block has invalid colors');
        for (const char of run.text) {
            if (glyphs.has(char)) continue;
            const glyph = source && Object.hasOwn(source, char) ? source[char] : undefined;
            if (glyphs.size >= 4096 || !glyph || !Number.isFinite(glyph.width) || glyph.width < 0 || glyph.width > 4000
                || !isList(glyph.path) || glyph.path.length > 2048 || (segments += glyph.path.length) > 120_000 || !glyph.path.every(validOutline)) {
                throw new RangeError('Editable OCR requires a valid outline for each character');
            }
            if (!glyph.path.length && !/^\s$/u.test(char)) throw new RangeError('Editable OCR has an empty outline');
            const coordinates = glyph.path.flatMap(([, ...numbers]) => numbers);
            const xs = coordinates.filter((_: unknown, index: number) => index % 2 === 0);
            const ys = coordinates.filter((_: unknown, index: number) => index % 2 !== 0);
            const bounds: Box = coordinates.length ? [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)] : [0,0,0,0];
            glyphs.set(char, { ...glyph, bounds });
        }
    }
    return (char: string) => {
        const glyph = glyphs.get(char);
        if (!glyph) throw new RangeError('Editable OCR requires a valid outline for each character');
        return glyph;
    };
}

function visibleTextGeometry(characters: string[], glyphs: (character:string)=>PreparedGlyph, rect: Box) {
    let cursor = 0;
    let left = 0, bottom = 0, right = 0, top = 0;
    for (const char of characters) {
        const { width, bounds } = glyphs(char);
        left = Math.min(left, cursor + bounds[0]);
        bottom = Math.min(bottom, bounds[1]);
        right = Math.max(right, cursor + bounds[2]);
        top = Math.max(top, bounds[3]);
        cursor += width;
    }
    const w = rect[2] - rect[0], h = rect[3] - rect[1];
    const size = h * .92 / Math.max(1, top - bottom) * 1000;
    const scale = w * .98 / Math.max(1, right - left, cursor - left) / (size / 1000);
    return { size, scale: scale*100, x: rect[0] + w*.01 - left*(size/1000)*scale,
        y: rect[1] + h*.04 - bottom*(size/1000) };
}

function unicodeMap(characters: string[]) {
    const rows = characters.map((char, index) =>
        '<' + (index+1).toString(16).padStart(2, '0') + '> <' + encodePdfTextStringHex(char).slice(4) + '>');
    const blocks: string[] = [];
    for (let offset=0; offset<rows.length; offset+=64) {
        const block=rows.slice(offset, offset+64);
        blocks.push(block.length + ' beginbfchar\n' + block.join('\n') + '\nendbfchar');
    }
    return ascii('/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n'
        + '/CIDSystemInfo << /Registry (Mokrew) /Ordering (OCR) /Supplement 0 >> def\n/CMapName /MokrewOCR def\n/CMapType 2 def\n'
        + '1 begincodespacerange\n<00> <FF>\nendcodespacerange\n' + blocks.join('\n')
        + '\nendcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n');
}

export function buildPdfOcrLayers(model: PdfDocumentModel, command: OcrCommand) {
    const editing = command.kind === 'pdf.editOcrBlock';
    const visible = command.kind === 'pdf.writeOcrEditableBlocks' || editing;
    const plan = editing ? [planPdfOcrBlockEdit(model,command)] : planPdfOcrLayers(model,command);
    const prepared = visible ? validateEditableGlyphs(plan, command.glyphs) : undefined;
    const objects: {ref: PdfRefValue; value: PdfValue}[] = [];
    const contentStreams: {ref: PdfRefValue; ast: ContentAst}[] = [];
    let sequence = maxPdfObjectNumber(model);
    const add = (value: PdfValue) => {
        const target = ref(++sequence);
        objects.push({ ref: target, value });
        return target;
    };
    const addContent = (operations: ReturnType<typeof operation>[], metadata?: Record<string, PdfValue>) => {
        const ref = add(stream(Buffer.alloc(0), metadata));
        contentStreams.push({ ref, ast: createPdfAuthoredContentStreamAst(model, ref, operations) });
        return ref;
    };
    // A blank glyph keeps the searchable layer invisible even in viewers that ignore Tr for Type 3.
    const hiddenGlyph = visible ? undefined : addContent([operation('d1', [1000, 0, 0, 0, 1000, 1000])]);
    const glyphRefs = new Map<string,PdfRefValue>();
    for (const { page, region, runs, target, matrix = pdfPageToUserTransform(page) } of plan) {
        if (!isPdfRef(page.pageRef)) throw new Error('PDF OCR requires an indirect page dictionary');
        const scope = region && transformPdfOcrBox(region, matrix);
        const runBoxes = visible && !editing ? runs.map(run => transformPdfOcrBox(run.rect, matrix)) : [];
        let hasBoundary = false;
        let editIndex = -1;
        const contents = contentsOf(model, page).filter((value, index) => {
            const content = model.resolve(value);
            if (!isPdfStream(content)) return true;
            const meta = content.dict.entries;
            if (privateValue(meta, 'MokrewOCRBoundary') === true) hasBoundary = true;
            if (editing) {
                if (value === target) { editIndex = index; return false }
                return true;
            }
            if (privateValue(meta, 'MokrewOCR') !== true) return true;
            const bounds = privateValue(meta, 'MokrewOCRBounds');
            if (visible) return !validBox(bounds) || !runBoxes.some(box => intersects(box, bounds));
            return editableBlock(meta) || scope && validBox(bounds) && !intersects(scope, bounds);
        });
        if (!hasBoundary && contents.length && !editing) {
            const head = addContent([operation('q')], { MokrewOCRBoundary:true });
            const tail = addContent([operation('Q')], { MokrewOCRBoundary:true });
            contents.unshift(head);
            contents.push(tail);
        }
        const resources = { ...page.resources.entries };
        const original = model.resolve(resources.Font);
        const fonts = { ...(isPdfDict(original) ? original.entries : {}) };
        const activeFonts = new Set(contents.flatMap(value => {
            const content = model.resolve(value);
            if (!isPdfStream(content) || privateValue(content.dict.entries,'MokrewOCR')!==true) return [];
            const names=privateValue(content.dict.entries,'MokrewOCRFonts');
            return isList(names) ? names.filter(isPdfName).map(item=>item.value) : [];
        }));
        for (const key of Object.keys(fonts)) {
            const source = model.resolve(fonts[key]);
            if (isPdfDict(source) && privateValue(source.entries, 'MokrewOCRFont') === true && !activeFonts.has(key)) delete fonts[key];
        }
        const outputRuns = visible ? runs : runs.filter(run => {
            const box = transformPdfOcrBox(run.rect, matrix);
            return !contents.some(value => {
                const content = model.resolve(value);
                if (!isPdfStream(content)||!editableBlock(content.dict.entries)) return false;
                const bounds=privateValue(content.dict.entries,'MokrewOCRBounds');
                return validBox(bounds) && intersects(box,bounds);
            });
        });
        const characters = Array.from(new Set(outputRuns.flatMap(run => Array.from(run.text))));
        const codes = new Map<string,{resource:string;code:number}>();
        let fontIndex = 0;
        for (let offset=0; offset<characters.length; offset+=255) {
            const group = characters.slice(offset,offset+255);
            let resource: string;
            do { resource = 'MokrewOCR' + (++fontIndex) } while (Object.hasOwn(fonts, resource));
            const labels = group.map((char,index) => {
                const code = index+1;
                codes.set(char, { resource, code });
                return 'g'+code;
            });
            const widths = group.map(char => prepared ? prepared(char).width : 1000);
            const bbox = prepared ? group.map(char => prepared(char).bounds).reduce<Box>((a, b) =>
                [Math.min(a[0],b[0]), Math.min(a[1],b[1]), Math.max(a[2],b[2]), Math.max(a[3],b[3])], [0,0,0,0]) : [0,0,1000,1000];
            const refs = group.map(char => {
                if (!prepared) return hiddenGlyph;
                if (!glyphRefs.has(char)) {
                    const { width, bounds, path } = prepared(char);
                    const outline = path.map(([operatorName, ...operands]) => operation(operatorName, operands));
                    if (outline.length) outline.push(operation('f'));
                    glyphRefs.set(char, addContent([operation('d1', [width, 0, ...bounds]), ...outline]));
                }
                return glyphRefs.get(char);
            });
            fonts[resource] = add(dict({
                Type:name('Font'), Subtype:name('Type3'), Name:name(resource), MokrewOCRFont:true,
                FontBBox:bbox, FontMatrix:[.001,0,0,.001,0,0],
                CharProcs:dict(Object.fromEntries(labels.map((label,index) => [label,itemAt(refs, index)]))),
                Encoding:dict({ Type:name('Encoding'), Differences:[1,...labels.map(name)] }),
                FirstChar:1, LastChar:group.length, Widths:widths, Resources:dict({}),
                ToUnicode:add(stream(unicodeMap(group))),
            }));
        }
        for (const { text, rect, cover=rect, confidence, background, color, corrected,recognition } of outputRuns) {
            const used = new Set<string>();
            const encoded: {resource:string; hex:string}[] = [];
            const glyphs = Array.from(text);
            for (const char of glyphs) {
                const encodedChar = codes.get(char);
                if(!encodedChar) throw new Error('Missing OCR character code');
                const { code, resource } = encodedChar;
                used.add(resource);
                const hex = code.toString(16).padStart(2,'0');
                const last = encoded.at(-1);
                if (last?.resource === resource) last.hex += hex;
                else encoded.push({ resource, hex });
            }
            const height = rect[3]-rect[1], width = rect[2]-rect[0];
            const { size, scale, x, y } = prepared ? visibleTextGeometry(glyphs, prepared, rect)
                : { size:height, scale:width/(glyphs.length*height)*100, x:rect[0], y:rect[1] };
            const [a,b,c,d,e,f] = matrix;
            const textMatrix = [a,b,c,d,a*x+c*y+e,b*x+d*y+f];
            const drawText = [operation('BT'), operation('Tr', [visible ? 0 : 3]), operation('Tz', [scale]),
                operation('Tm', textMatrix), ...encoded.flatMap(({resource, hex}) => [
                    operation('Tf', [name(resource), size]), operation('Tj', [Buffer.from(hex, 'hex').toString('latin1')]),
                ]), operation('ET')];
            const paint = visible ? [operation('q'), operation('cm', matrix), operation('rg', background),
                operation('re', [cover[0], cover[1], cover[2]-cover[0], cover[3]-cover[1]]), operation('f'),
                operation('Q'), operation('rg', color)] : [];
            const block = addContent([operation('q'), ...paint, ...drawText, operation('Q')], {
                MokrewOCR:true, MokrewOCRBounds:transformPdfOcrBox(rect,matrix), MokrewOCRConfidence:confidence,
                ...(typeof corrected==='boolean'?{MokrewOCRCorrected:corrected}:{}),
                ...(recognition?{MokrewRecognition:dict({Channel:name(recognition.channel),
                    RequestRevision:recognition.revision,SourceRevision:recognition.pageRevision,Line:recognition.line,
                    Input:recognition.input,Languages:recognition.languages,ReviewCount:recognition.reviewed,
                    Confirmed:recognition.confirmed})}:{}),
                MokrewOCRFonts:[...used].map(name),
                ...(visible ? { MokrewOCRText:Buffer.from(encodePdfTextStringHex(text),'hex').toString('latin1'),
                    MokrewOCRBox:rect, MokrewOCRCover:cover, MokrewOCRMatrix:matrix, MokrewOCRBackground:background, MokrewOCRColor:color } : {}),
            });
            if (editing) {
                contents.splice(editIndex, 0, block);
            } else contents.push(block);
        }
        resources.Font = dict(fonts);
        objects.push({ ref:page.pageRef, value:dict({ ...page.dict.entries, Resources:dict(resources), Contents:contents }) });
    }
    return { objects, contentStreams };
}
