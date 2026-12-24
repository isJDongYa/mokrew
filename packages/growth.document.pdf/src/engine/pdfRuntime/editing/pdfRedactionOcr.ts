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
import { isList } from '@mokrew/contracts/field-values';
import type { PdfMatrix, PdfTextState } from '../pdfTypes.js';
import type { PdfDictValue, PdfPageModel, PdfStreamValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { privateValue } from '../privateEntries.js';
import { readPdfDocumentContentStreamAst } from '../document/pdfDocumentAst.js';
import { multiplyPdfMatrix } from '../geometry/pdfGeometry.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfName, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { boxPolygon, covers, normalizedBox, point } from './pdfRedactionCoverage.js';

const invalidOcr = () => new Error('The OCR source geometry could not be verified. No copy was created.');
const approximately = (a: number,b: number | undefined) => b!==undefined && Math.abs(a-b) < .0005;

type Operands = ReturnType<typeof readPdfDocumentContentStreamAst>['nodes'][number]['operands'];
type Polygon = ReturnType<typeof boxPolygon>;
type GlyphGeometry = {width: number; dy:number; polygon:Polygon; outline:boolean};

function expectedNumbers(values: Operands | undefined, length: number) {
    if (!values || values.length!==length || !values.every((n): n is number=>typeof n==='number'&&Number.isFinite(n)))
        throw invalidOcr();
    return values;
}

function matrixValues(values: Operands | undefined): PdfMatrix {
    const [a,b,c,d,e,f] = expectedNumbers(values,6);
    if (a===undefined || b===undefined || c===undefined || d===undefined || e===undefined || f===undefined)
        throw invalidOcr();
    return [a,b,c,d,e,f];
}

function glyphSource(model: PdfDocumentModel, font: PdfDictValue, code: number, blank: boolean, cache: Map<PdfStreamValue, GlyphGeometry>) {
    const widths = model.resolve(font.entries.Widths);
    const encoding = model.resolve(font.entries.Encoding);
    const mapping = isPdfDict(encoding) && model.resolve(encoding.entries.Differences);
    const procedures = model.resolve(font.entries.CharProcs);
    if (font.entries.FirstChar !== 1 || !isList(widths) || !isList(mapping) || mapping[0] !== 1) throw invalidOcr();
    const name = pdfNameValue(mapping[code]);
    const width = widths[code-1];
    const stream = name && isPdfDict(procedures) && model.resolve(procedures.entries[name]);
    if (name !== 'g' + code || typeof width!=='number' || !Number.isFinite(width) || !isPdfStream(stream)) throw invalidOcr();
    if (!cache.has(stream)) {
        const { nodes, trailingOperandCount } = readPdfDocumentContentStreamAst(model, stream);
        if (trailingOperandCount || nodes[0]?.operator !== 'd1' || !nodes.slice(1).every(node => 'mlchf'.includes(node.operator) && node.operator.length === 1)) {
            throw invalidOcr();
        }
        const [dx,dy,...box] = matrixValues(nodes[0].operands);
        const bounds=normalizedBox(box);
        if(!bounds) throw invalidOcr();
        const polygon = boxPolygon(bounds);
        for (const { operator,operands } of nodes.slice(1)) {
            const expected = operator === 'c' ? 6 : operator === 'm' || operator === 'l' ? 2 : 0;
            const coordinates=expectedNumbers(operands,expected);
            for (let i=0; i<expected; i+=2) {
                const [x,y] = coordinates.slice(i,i+2);
                if (x===undefined||y===undefined) throw invalidOcr();
                if (x<bounds[0] || x>bounds[2] || y<bounds[1] || y>bounds[3]) throw invalidOcr();
            }
        }
        cache.set(stream,{ width:dx, dy, polygon, outline:nodes.length !== 1 });
    }
    const geometry = cache.get(stream);
    if (!geometry || !approximately(geometry.width,width) || geometry.dy !== 0 || blank && (geometry.outline || width !== 1000)) throw invalidOcr();
    return geometry;
}

export function verifyNativePdfOcrBounds(model: PdfDocumentModel, page: PdfPageModel, stream: PdfStreamValue, state: {ctm:PdfMatrix; text:PdfTextState; pathOpen:boolean}, pageMatrix: PdfMatrix) {
    const entries = stream.dict.entries;
    const bounds = normalizedBox(privateValue(entries, 'MokrewOCRBounds'));
    if (!bounds || bounds[0] >= bounds[2] || bounds[1] >= bounds[3] || state.ctm.some((n,i) => n !== pageMatrix[i])
        || state.text.charSpacing !== 0 || state.text.wordSpacing !== 0 || state.text.textRise !== 0) throw invalidOcr();
    const { nodes, trailingOperandCount } = readPdfDocumentContentStreamAst(model, stream);
    const visible = typeof privateValue(entries, 'MokrewOCRText') === 'string';
    const grammar = visible ? /^q q cm rg re f Q rg BT Tr Tz Tm (?:Tf Tj )+ET Q$/u
        : /^q BT Tr Tz Tm (?:Tf Tj )+ET Q$/u;
    if (trailingOperandCount || !grammar.test(nodes.map(node => node.operator).join(' '))
        || nodes.find(node => node.operator === 'Tr')?.operands[0] !== (visible ? 0 : 3)) throw invalidOcr();
    const [scale] = expectedNumbers(nodes.find(node => node.operator === 'Tz')?.operands,1);
    const transform = matrixValues(nodes.find(node => node.operator === 'Tm')?.operands);
    if (scale===undefined || scale <= 0) throw invalidOcr();
    const recorded = boxPolygon(bounds);
    const padding = boxPolygon([bounds[0]-.0005,bounds[1]-.0005,bounds[2]+.0005,bounds[3]+.0005]);
    const match = (actual: Polygon) => {
        const xs = actual.map(p => p[0]);
        const ys = actual.map(p => p[1]);
        const box = [Math.min(...xs),Math.min(...ys),Math.max(...xs),Math.max(...ys)];
        if (box.some((value,i) => !approximately(value,bounds[i]))) throw invalidOcr();
    }
    if (visible) {
        const matrix = matrixValues(nodes[2]?.operands);
        const [x,y,width,height] = expectedNumbers(nodes[4]?.operands,4);
        if (x===undefined || y===undefined || width===undefined || height===undefined) throw invalidOcr();
        if (width <= 0 || height <= 0 || matrix.slice(0,4).some((value,i) => !approximately(value,transform[i]))) throw invalidOcr();
        match(boxPolygon([x,y,x+width,y+height]).map(p => point(matrix,p)));
    }
    const names = privateValue(entries,'MokrewOCRFonts');
    const fontNames = new Set(isList(names) ? names.filter(isPdfName).map(font=>font.value) : []);
    const fonts = model.resolve(page.resources?.entries.Font);
    const cache = new Map<PdfStreamValue,GlyphGeometry>();
    let cursor = 0;
    let lineHeight: number | undefined;
    for (let i=nodes.findIndex(node => node.operator === 'Tf'); nodes[i]?.operator === 'Tf'; i+=2) {
        const set=nodes[i], show=nodes[i+1];
        if(!set || !show || set.operands.length!==2 || show.operands.length!==1) throw invalidOcr();
        const [fontName,size] = set.operands, data=show.operands[0];
        if (!isPdfName(fontName) || !fontNames.has(fontName.value) || !isPdfDict(fonts)
            || typeof data!=='string' || !data.length || typeof size!=='number' || !(size>0) || !Number.isFinite(size)) throw invalidOcr();
        const font=model.resolve(fonts.entries[fontName.value]);
        if (!isPdfDict(font)) throw invalidOcr();
        const matrix=font.entries.FontMatrix;
        if (privateValue(font.entries, 'MokrewOCRFont') !== true || pdfNameValue(font.entries.Subtype) !== 'Type3'
            || !isList(matrix) || matrix.length !== 6 || matrix.some((n,i) => n !== (i === 0 || i === 3 ? .001 : 0))) throw invalidOcr();
        if (lineHeight !== undefined && lineHeight !== size) throw invalidOcr();
        lineHeight = size;
        const horizontal = size * scale / 100;
        for (const code of Buffer.from(data,'latin1')) {
            const glyph = glyphSource(model,font,code,!visible,cache);
            if (visible && glyph.outline) {
                const placed = multiplyPdfMatrix(transform,[horizontal/1000,0,0,size/1000,cursor,0]);
                if (!covers(padding,glyph.polygon.map(p => point(placed,p)))) throw invalidOcr();
            }
            cursor += glyph.width * horizontal / 1000;
        }
    }
    if (lineHeight===undefined) throw invalidOcr();
    if (!visible) match(boxPolygon([0,0,cursor,lineHeight]).map(p => point(transform,p)));
    return recorded;
}
