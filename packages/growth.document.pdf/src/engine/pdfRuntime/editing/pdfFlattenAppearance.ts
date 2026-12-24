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
import { optionalField } from '@mokrew/contracts/field-values';
import type { PdfAnnotationSnapshot, PdfFormFieldSnapshot } from '../pdfTypes.js';
import type { ContentAst } from '../document/pdfDocumentContentAst.js';
import type { ObjectWriter, Entries } from './pdfCatalogWriter.js';
import { isRectangle } from './pdfAnnotationCommands.js';
import type { PdfDictValue, PdfRefValue, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { usePdfBorderStyle } from '../document/pdfAnnotationSemantics.js';
import { rgbColor } from '../content/pdfAnnotationAppearanceCommands.js';
import { normalPdfAnnotationAppearanceValue, pdfAnnotationBorderWidth, pdfAnnotationIsVisible, pdfAnnotationRequiresPaintedAppearance } from '../document/pdfAnnotationAppearanceResolver.js';
import { pdfAppearancePlacement } from '../geometry/pdfAnnotationGeometry.js';
import { pdfNameValue, pdfNumberArray } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfRef, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { createPdfAuthoredContentStreamAst, readEditedPdfContentStreams } from '../document/pdfDocumentContentAst.js';
import { copyPdfContentDraft } from './pdfAuthoredContentDraft.js';
import { createPdfShapeAnnotationAppearanceStream, pdfShapeAnnotationStyle } from './pdfShapeAnnotationEditing.js';
import { createFormTextAppearanceStream, formTextAppearancePlan } from './pdfTextAppearanceEditing.js';
import { pdfName, pdfStream } from '@mokrew/document/pdf/syntax/pdfObjectValues';

export type AddContentStream = (ref:PdfRefValue, ast:ContentAst) => void;
interface Placement {
    stream: PdfStreamValue;
    ref?: PdfRefValue;
    fit: number[];
    structParent?: number;
    optionalContent?: PdfValue;
    frame?: string[];
}

function linkFrame(model: PdfDocumentModel,annotation: PdfDictValue,rect: number[]){
    const read=(v: PdfValue | undefined)=>model.resolve(v);
    const bs=usePdfBorderStyle(model,annotation.entries) ? read(annotation.entries.BS) : undefined;
    const style=isPdfDict(bs) ? bs.entries : undefined;
    const rawBorder=read(annotation.entries.Border);
    const border=Array.isArray(rawBorder) ? rawBorder : undefined;
    const width=pdfAnnotationBorderWidth(model,annotation);
    if(!(width>0)||!isRectangle(rect))return [];
    const color=pdfNumberArray(read(annotation.entries.C) ?? [0]);
    if(color?.length===0)return [];
    const op=color?.length===1 ? 'G' : color?.length===3 ? 'RG' : color?.length===4 ? 'K' : undefined;
    const kind=pdfNameValue(read(style?.S))??'S';
    if(!op||!color||color.some(x=>x<0||x>1)||!['S','U','D'].includes(kind)
        || (!style && border && (border[0]||border[1])))throw new Error('无法将此链接的边框样式转换为线条。');
    const dash=pdfNumberArray(style ? kind==='D'?read(style.D)??[3]:[] : read(border?.[3])??[]);
    if(!dash||dash.length>64||dash.some(x=>x<0)||dash.length&&!dash.some(Boolean))
        throw new Error('链接边框的虚线间隔无效。');
    const [l,b,r,t]=rect;
    if(![l,b,r,t,width].every(Number.isFinite)||width>14400)throw new Error('链接边框的范围无效。');
    const numbers=(xs: number[])=>xs.map(x=>x.toFixed(8)).join(' ');
    return ['q',numbers(color)+' '+op,numbers([width])+' w','['+numbers(dash)+'] 0 d',
        kind==='U'?numbers([l,b])+' m '+numbers([r,b])+' l S':numbers([l,b,r-l,t-b])+' re S','Q'];
}

export function planPdfFlattenAppearance(model: PdfDocumentModel, annotation: PdfDictValue, field: PdfFormFieldSnapshot | undefined, snapshot: PdfAnnotationSnapshot,includeLinkBorder=false): Placement | undefined {
    const read = (key: string) => model.resolve(annotation.entries[key]);
    const sourceRect = pdfNumberArray(read('Rect'));
    const structParent = model.resolve(annotation.entries.StructParent);
    const tagged = typeof structParent === 'number' && Number.isInteger(structParent) && structParent >= 0;
    const rect = sourceRect ?? (tagged ? [0, 0, 1, 1] : []);
    if (!pdfAnnotationIsVisible(annotation, 'View', model.objects)) {
        return tagged ? { stream: emptyAppearance(), fit: [1, 0, 0, 1, 0, 0], structParent } : undefined;
    }
    const subtype = pdfNameValue(read('Subtype'));
    const reference = normalPdfAnnotationAppearanceValue(model.objects, annotation);
    const frame=subtype==='Link' && (includeLinkBorder||!reference)?linkFrame(model,annotation,rect):[];
    let stream = model.resolve(reference);
    if (!isPdfStream(stream)) {
        if (field && ['Tx', 'Ch'].includes(field.type ?? '') && rect.length === 4) {
            const plan = formTextAppearancePlan(model, field, field.value ?? '');
            stream = createFormTextAppearanceStream(plan, { ...snapshot, rect });
        } else if (subtype==='Link' && frame.length) {
            stream=emptyAppearance();
        } else if (subtype === 'Square' && rect.length === 4) {
            const alpha = read('CA');
            stream = createPdfShapeAnnotationAppearanceStream(pdfShapeAnnotationStyle({ shapeType: 'Square', geometry: rect,
                color: rgbColor(read('C')) ?? [0, 0, 0], ...optionalField('fillColor', rgbColor(read('IC')) ?? undefined),
                width: pdfAnnotationBorderWidth(model, annotation), opacity: typeof alpha === 'number' ? alpha : 1 }));
        } else if (!pdfAnnotationRequiresPaintedAppearance(model, annotation)) {
            return tagged ? { stream: emptyAppearance(), fit: [1, 0, 0, 1, 0, 0], structParent } : undefined;
        } else throw new Error(`PDF ${subtype} has no flattenable normal appearance`);
    }
    const bbox = pdfNumberArray(model.resolve(stream.dict.entries.BBox));
    const matrix = pdfNumberArray(model.resolve(stream.dict.entries.Matrix));
    const placement = bbox && pdfAppearancePlacement(rect, bbox, matrix ?? undefined);
    if (!placement) throw new Error(`PDF ${subtype} has invalid appearance bounds`);
    return { stream, frame, ...((isPdfRef(reference)) && { ref: reference }), fit: placement.fit,
        ...optionalField('optionalContent', annotation.entries.OC), ...(tagged ? { structParent } : {}) };
}

export function flattenAppearanceObject(model: PdfDocumentModel, placement: Placement, addObject: ObjectWriter['addObject'], addContentStream: AddContentStream, nextRef: ObjectWriter['nextRef']) {
    const { ref, stream, structParent } = placement;
    if (ref && structParent === undefined && pdfNameValue(model.resolve(stream.dict.entries.Subtype)) === 'Form') return ref;
    const copy = nextRef();
    const entries: Entries = { ...stream.dict.entries, Type: pdfName('XObject'), Subtype: pdfName('Form') };
    if (structParent !== undefined) {
        delete entries.StructParents;
        entries.StructParent = structParent;
    }
    addObject(copy, copyPdfContentDraft(stream, entries));
    const content = ref && readEditedPdfContentStreams(model).get(objectKey(ref.objectNumber, ref.generationNumber));
    if (content) addContentStream(copy, createPdfAuthoredContentStreamAst(model, copy, content.nodes, content));
    return copy;
}

function emptyAppearance() {
    return pdfStream(Buffer.alloc(0), { Type: pdfName('XObject'), Subtype: pdfName('Form'), BBox: [0, 0, 1, 1] });
}
