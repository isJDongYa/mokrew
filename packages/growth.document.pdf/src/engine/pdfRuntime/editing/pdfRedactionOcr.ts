import type { PdfMatrix } from '../pdfTypes.js';
import type { PdfDictValue, PdfNameValue, PdfPageModel, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { privateValue } from '../privateEntries.js';
import { readPdfDocumentContentStreamAst } from '../document/pdfDocumentAst.js';
import { multiplyPdfMatrix } from '../geometry/pdfGeometry.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfName, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { boxPolygon, covers, normalizedBox, point } from './pdfRedactionCoverage.js';

const invalidOcr = () => new Error('The OCR source geometry could not be verified. No copy was created.');
const approximately = (a: number,b: number | undefined) => Math.abs(a-b!) < .0005;

function expectedNumbers(values: readonly any[], length: number) {
    if (values.length !== length || !values.every(Number.isFinite)) throw invalidOcr();
    return values;
}

function glyphSource(model: PdfDocumentModel, font: PdfDictValue, code: number, blank: boolean, cache: Map<PdfStreamValue, any>) {
    const widths = model.resolve(font.entries.Widths);
    const encoding = model.resolve(font.entries.Encoding);
    const mapping = model.resolve((encoding as PdfDictValue)?.entries?.Differences);
    const procedures = model.resolve(font.entries.CharProcs);
    if (font.entries.FirstChar !== 1 || !Array.isArray(widths) || !Array.isArray(mapping) || mapping[0] !== 1) throw invalidOcr();
    const name = pdfNameValue(mapping[code]);
    const width = widths[code-1];
    const stream = name && model.resolve((procedures as PdfDictValue)?.entries[name]);
    if (name !== 'g' + code || !Number.isFinite(width) || !isPdfStream(stream)) throw invalidOcr();
    if (!cache.has(stream)) {
        const { nodes, trailingOperandCount } = readPdfDocumentContentStreamAst(model, stream);
        if (trailingOperandCount || nodes[0]?.operator !== 'd1' || !nodes.slice(1).every(node => 'mlchf'.includes(node.operator) && node.operator.length === 1)) {
            throw invalidOcr();
        }
        const [dx,dy,...box] = expectedNumbers(nodes[0].operands,6);
        const polygon = boxPolygon(normalizedBox(box)!);
        for (const { operator,operands } of nodes.slice(1)) {
            const expected = operator === 'c' ? 6 : operator === 'm' || operator === 'l' ? 2 : 0;
            expectedNumbers(operands,expected);
            for (let i=0; i<expected; i+=2) {
                const [x,y] = operands.slice(i,i+2) as [number, number];
                if (x < polygon[0]![0] || x > polygon[2]![0] || y < polygon[0]![1] || y > polygon[2]![1]) throw invalidOcr();
            }
        }
        cache.set(stream,{ width:dx, dy, polygon, outline:nodes.length !== 1 });
    }
    const geometry = cache.get(stream);
    if (!approximately(geometry.width,width as number | undefined) || geometry.dy !== 0 || blank && (geometry.outline || width !== 1000)) throw invalidOcr();
    return geometry;
}

export function verifyNativePdfOcrBounds(model: PdfDocumentModel, page: PdfPageModel, stream: PdfStreamValue, state: Record<string, any>, pageMatrix: PdfMatrix) {
    const entries = stream.dict.entries;
    const bounds = normalizedBox(privateValue(entries, 'MokrewOCRBounds') as PdfValue[]);
    if (!bounds || bounds[0]! >= bounds[2]! || bounds[1]! >= bounds[3]! || state.ctm.some((n: any,i: number) => n !== pageMatrix[i])
        || state.text.charSpacing !== 0 || state.text.wordSpacing !== 0 || state.text.textRise !== 0) throw invalidOcr();
    const { nodes, trailingOperandCount } = readPdfDocumentContentStreamAst(model, stream);
    const visible = typeof privateValue(entries, 'MokrewOCRText') === 'string';
    const grammar = visible ? /^q q cm rg re f Q rg BT Tr Tz Tm (?:Tf Tj )+ET Q$/u
        : /^q BT Tr Tz Tm (?:Tf Tj )+ET Q$/u;
    if (trailingOperandCount || !grammar.test(nodes.map(node => node.operator).join(' '))
        || nodes.find(node => node.operator === 'Tr')!.operands[0] !== (visible ? 0 : 3)) throw invalidOcr();
    const [scale] = expectedNumbers(nodes.find(node => node.operator === 'Tz')!.operands,1);
    const transform = expectedNumbers(nodes.find(node => node.operator === 'Tm')!.operands,6);
    if (scale <= 0) throw invalidOcr();
    const recorded = boxPolygon(bounds);
    const padding = boxPolygon([bounds[0]!-.0005,bounds[1]!-.0005,bounds[2]!+.0005,bounds[3]!+.0005]);
    function match(actual: any[]) {
        const xs = actual.map(p => p[0]);
        const ys = actual.map(p => p[1]);
        const box = [Math.min(...xs),Math.min(...ys),Math.max(...xs),Math.max(...ys)];
        if (box.some((value,i) => !approximately(value,bounds![i]))) throw invalidOcr();
    }
    if (visible) {
        const matrix = expectedNumbers(nodes[2]!.operands,6);
        const [x,y,width,height] = expectedNumbers(nodes[4]!.operands,4);
        if (width <= 0 || height <= 0 || matrix.slice(0,4).some((value,i) => !approximately(value,transform[i]))) throw invalidOcr();
        match(boxPolygon([x,y,x+width,y+height]).map(p => point(matrix,p)));
    }
    const fontNames = new Set(((Array.isArray(privateValue(entries, 'MokrewOCRFonts')) ? privateValue(entries, 'MokrewOCRFonts') : []) as PdfValue[]).filter(isPdfName).map((font) => font.value));
    const fonts = model.resolve(page.resources?.entries.Font);
    const cache = new Map();
    let cursor = 0;
    let lineHeight;
    for (let i=nodes.findIndex(node => node.operator === 'Tf'); nodes[i]?.operator === 'Tf'; i+=2) {
        const [fontName, size] = nodes[i]!.operands as [PdfNameValue, number];
        const data = nodes[i+1]!.operands[0];
        if (nodes[i]!.operands.length !== 2 || nodes[i+1]!.operands.length !== 1 || !fontNames.has(pdfNameValue(fontName)!)
            || typeof data !== 'string' || !data.length || !(size > 0) || !Number.isFinite(size)) throw invalidOcr();
        const font = model.resolve((fonts as PdfDictValue)?.entries[(fontName as Record<string, any>).value]);
        const matrix = (font as PdfDictValue)?.entries?.FontMatrix;
        if (!isPdfDict(font) || privateValue(font.entries, 'MokrewOCRFont') !== true || pdfNameValue(font.entries.Subtype) !== 'Type3'
            || !Array.isArray(matrix) || matrix.length !== 6 || matrix.some((n,i) => n !== (i === 0 || i === 3 ? .001 : 0))) throw invalidOcr();
        if (lineHeight !== undefined && lineHeight !== size) throw invalidOcr();
        lineHeight = size;
        const horizontal = size * scale / 100;
        for (const code of Buffer.from(data,'latin1')) {
            const glyph = glyphSource(model,font,code,!visible,cache);
            if (visible && glyph.outline) {
                const placed = multiplyPdfMatrix(transform,[horizontal/1000,0,0,size/1000,cursor,0]);
                if (!covers(padding,glyph.polygon.map((p: any) => point(placed,p)))) throw invalidOcr();
            }
            cursor += glyph.width * horizontal / 1000;
        }
    }
    if (!visible) match(boxPolygon([0,0,cursor,lineHeight]).map(p => point(transform,p)));
    return recorded;
}
