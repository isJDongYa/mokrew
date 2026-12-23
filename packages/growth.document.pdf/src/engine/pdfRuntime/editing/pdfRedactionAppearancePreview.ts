import type { PdfDictValue, PdfStreamValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { pdfRedactionPath, pdfRedactionPolygons } from '../geometry/pdfRedactionGeometry.js';
import { decodePdfTextString } from '@mokrew/document/pdf/syntax/pdfTextString';
import { pdfNameValue, pdfNumberArray } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { existingPdfAnnotationContext } from './pdfAnnotationEditingContext.js';
import { pdfAuthoredContentDraft, stagePdfAuthoredContentDrafts } from './pdfAuthoredContentDraft.js';
import { maxPdfObjectNumber, pdfDict as dict, pdfName as name, pdfRef as ref } from '@mokrew/document/pdf/syntax/pdfObjectValues';

function exactRgb(value: unknown) {
    const rgb = pdfNumberArray(value);
    return rgb?.length === 3 && rgb.every(channel => Number.isFinite(channel) && channel >= 0 && channel <= 1) ? rgb : undefined;
}

function overlayBounds(model: PdfDocumentModel, appearance: PdfStreamValue, nominalBounds: number[]) {
    const box = pdfNumberArray(model.resolve(appearance.dict.entries.BBox));
    const matrix = pdfNumberArray(model.resolve(appearance.dict.entries.Matrix)) ?? [1, 0, 0, 1, 0, 0];
    if (box?.length !== 4 || matrix.length !== 6) throw new Error('The PDF redaction overlay has invalid geometry');
    const [a, b, c, d, e, f] = (matrix) as [number, number, number, number, number, number];
    const [x0, y0, x1, y1] = box;
    const corners = [[x0,y0], [x0,y1], [x1,y0], [x1,y1]].map(([x,y]) => [a*x!+c*y!+e, b*x!+d*y!+f]);
    return [
        Math.min(nominalBounds[0]!, ...corners.map(point => point[0]!)),
        Math.min(nominalBounds[1]!, ...corners.map(point => point[1]!)),
        Math.max(nominalBounds[2]!, ...corners.map(point => point[0]!)),
        Math.max(nominalBounds[3]!, ...corners.map(point => point[1]!)),
    ];
}

export function planPdfRedactionAppearancePreview(model: PdfDocumentModel, pageNumber: number, annotationId: string) {
    const page = Number.isSafeInteger(pageNumber) ? model.getPages()[pageNumber - 1] : undefined;
    if (!page) throw new RangeError('Choose an existing PDF page');
    const { ref: target, object } = existingPdfAnnotationContext(model, page, annotationId);
    const entries = (object.value! as PdfDictValue).entries;
    const read = (key: string) => model.resolve(entries[key]);
    if (pdfNameValue(read('Subtype')) !== 'Redact') throw new Error('Choose a PDF redaction mark to preview');
    const rect = pdfNumberArray(read('Rect'));
    if (rect?.length !== 4 || !rect.every(Number.isFinite)) throw new Error('PDF redaction mark has an invalid rectangle');
    const [left,bottom,right,top] = [Math.min(rect[0]!,rect[2]!), Math.min(rect[1]!,rect[3]!), Math.max(rect[0]!,rect[2]!), Math.max(rect[1]!,rect[3]!)];
    if (left >= right || bottom >= top) throw new RangeError('PDF redaction mark is empty');
    const polygons = pdfRedactionPolygons([left,bottom,right,top], read('QuadPoints'));
    const appearance = read('RO');
    const useOverlay = isPdfStream(appearance);
    const fill = exactRgb(read('IC'));
    const nominal = [0,0,right-left,top-bottom];
    const bbox = useOverlay ? overlayBounds(model, appearance, nominal) : nominal;
    // The temporary normal appearance uses the same resources and PDF renderer as the reader.
    // The RO form retains its own matrix and aligns its origin with the annotation's lower left.
    const appearanceRef = ref(maxPdfObjectNumber(model) + 1);
    const contents = useOverlay ? '/Overlay Do\n' : fill
        ? fill.join(' ') + ' rg\n' + polygons.map(points => pdfRedactionPath(points,left,bottom)).join('\n') + '\nf\n' : '';
    const resources = useOverlay ? { XObject:dict({ Overlay:entries.RO }) } : {};
    const mutation = stagePdfAuthoredContentDrafts(model, { objects: [
        { ref:appearanceRef, value:pdfAuthoredContentDraft(contents, {
            Type:name('XObject'), Subtype:name('Form'), FormType:1, BBox:bbox, Resources:dict(resources),
        }) },
        { ref:target, value:dict({ ...entries, Rect:[left+bbox[0]!,bottom+bbox[1]!,left+bbox[2]!,bottom+bbox[3]!], AP:dict({ N:appearanceRef }) }) },
    ] });
    const text = useOverlay ? undefined : decodePdfTextString(read('OverlayText'));
    return {
        mutation, page, polygons,
        appearance:useOverlay ? 'overlay' : fill ? 'fill' : 'transparent',
        ...(text ? { label:{ text, defaultAppearance:read('DA'), repeat:read('Repeat') === true, justify:read('Q') } } : {}),
    };
}
