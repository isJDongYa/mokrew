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
import { boxPolygon, point } from './pdfRedactionCoverage.js';
import { pdfBoxCoordinates } from '@mokrew/document/pdf/document/pdfPageTree';
import { isPdfDict, type PdfStreamValue } from '@mokrew/document/pdf/syntax/pdfValues';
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

type Bounds=[number,number,number,number];
function overlayBounds(model: PdfDocumentModel, appearance: PdfStreamValue, nominalBounds: Bounds): Bounds {
    const box = pdfNumberArray(model.resolve(appearance.dict.entries.BBox));
    const matrix = pdfNumberArray(model.resolve(appearance.dict.entries.Matrix)) ?? [1, 0, 0, 1, 0, 0];
    if (box?.length !== 4 || matrix.length !== 6) throw new Error('The PDF redaction overlay has invalid geometry');
    const corners=boxPolygon(box).map(pair=>point(matrix,pair));
    return [
        Math.min(nominalBounds[0], ...corners.map(point => point[0])),
        Math.min(nominalBounds[1], ...corners.map(point => point[1])),
        Math.max(nominalBounds[2], ...corners.map(point => point[0])),
        Math.max(nominalBounds[3], ...corners.map(point => point[1])),
    ];
}

export function planPdfRedactionAppearancePreview(model: PdfDocumentModel, pageNumber: number, annotationId: string) {
    const page = Number.isSafeInteger(pageNumber) ? model.getPages()[pageNumber - 1] : undefined;
    if (!page) throw new RangeError('Choose an existing PDF page');
    const { ref: target, object } = existingPdfAnnotationContext(model, page, annotationId);
    if(!isPdfDict(object.value)) throw new Error('Invalid PDF redaction annotation dictionary');
    const entries = object.value.entries;
    const read = (key: string) => model.resolve(entries[key]);
    if (pdfNameValue(read('Subtype')) !== 'Redact') throw new Error('Choose a PDF redaction mark to preview');
    const rect = pdfNumberArray(read('Rect'));
    if (rect?.length !== 4 || !rect.every(Number.isFinite)) throw new Error('PDF redaction mark has an invalid rectangle');
    const [x0,y0,x1,y1] = pdfBoxCoordinates(rect);
    const [left,bottom,right,top]=[Math.min(x0,x1),Math.min(y0,y1),Math.max(x0,x1),Math.max(y0,y1)];
    if (left >= right || bottom >= top) throw new RangeError('PDF redaction mark is empty');
    const polygons = pdfRedactionPolygons([left,bottom,right,top], read('QuadPoints'));
    const appearance = read('RO');
    const useOverlay = isPdfStream(appearance);
    const fill = exactRgb(read('IC'));
    const nominal:Bounds = [0,0,right-left,top-bottom];
    const bbox = useOverlay ? overlayBounds(model, appearance, nominal) : nominal;
    // The temporary normal appearance uses the same resources and PDF renderer as the reader.
    // The RO form retains its own matrix and aligns its origin with the annotation's lower left.
    const appearanceRef = ref(maxPdfObjectNumber(model) + 1);
    const contents = useOverlay ? '/Overlay Do\n' : fill
        ? fill.join(' ') + ' rg\n' + polygons.map(points => pdfRedactionPath(points,left,bottom)).join('\n') + '\nf\n' : '';
    const resources = useOverlay && entries.RO !== undefined ? dict({ XObject:dict({ Overlay:entries.RO }) }) : dict({});
    const mutation = stagePdfAuthoredContentDrafts(model, { objects: [
        { ref:appearanceRef, value:pdfAuthoredContentDraft(contents, {
            Type:name('XObject'), Subtype:name('Form'), FormType:1, BBox:bbox, Resources:resources,
        }) },
        { ref:target, value:dict({ ...entries, Rect:[left+bbox[0],bottom+bbox[1],left+bbox[2],bottom+bbox[3]], AP:dict({ N:appearanceRef }) }) },
    ] });
    const text = useOverlay ? undefined : decodePdfTextString(read('OverlayText'));
    return {
        mutation, page, polygons,
        appearance:useOverlay ? 'overlay' : fill ? 'fill' : 'transparent',
        ...(text ? { label:{ text, defaultAppearance:read('DA'), repeat:read('Repeat') === true, justify:read('Q') } } : {}),
    };
}
