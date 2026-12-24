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
import { object, isObject, isList } from '@mokrew/contracts/field-values';
import {snapshotPdfSpecialAnnotation} from '../document/pdfSpecialAnnotationStructure.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import type {parsePdfDocumentModel} from '../document/pdfDocumentModel.js';
import {pdfStructureRefKey} from '../document/pdfDocumentStructureHelpers.js';
import {pdfNameValue} from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import {isPdfRef} from '@mokrew/document/pdf/syntax/pdfValues';
import {encodePdfTextStringHex} from '@mokrew/document/pdf/syntax/pdfTextString';
import {parseRefSnapshot} from './pdfEditingValidation.js';
import { resolvedPdfDict, resolvePdfArray } from './pdfSessionMutationValues.js';
import { pdfDict } from '@mokrew/document/pdf/syntax/pdfObjectValues';

type PdfModel = ReturnType<typeof parsePdfDocumentModel>;

export function planPdfModelMeasurementCaption(model:PdfModel,command:{
    pageNumber:number; annotationId:string; measurementRef:string; suffix:string;
}) {
    const {pageNumber,annotationId,measurementRef,suffix}=command;
    if (Number(effectivePdfVersion(model))<2 || !Number.isSafeInteger(pageNumber) || pageNumber<1
        || typeof suffix!=='string' || suffix.length>256) throw new RangeError('Choose a PDF 2.0 model measurement and a brief caption.');
    const page=model.getPages()[pageNumber-1];
    const annotationRef=resolvePdfArray(model,page?.dict.entries.Annots)
        .find(ref=>isPdfRef(ref) && 'annot:'+pdfStructureRefKey(ref)===annotationId);
    const annotation=resolvedPdfDict(model,annotationRef);
    const subtype=pdfNameValue(model.resolve(annotation?.entries.Subtype));
    if (subtype!=='RichMedia' && subtype!=='3D') throw new Error('The selected PDF annotation has no model measurements.');
    const details=snapshotPdfSpecialAnnotation(model,annotationRef,subtype,page);
    const annotationData=object(details);
    const views=annotationData.views;
    const view=object(annotationData.initial ?? object(annotationData.controls).view ?? (isList(views) ? views[0] : undefined));
    const target=isList(view.measurements) && view.measurements.some(item=>isObject(item) && item.objectRef===measurementRef);
    const ref=target ? parseRefSnapshot(measurementRef) : undefined;
    const measurement=ref && resolvedPdfDict(model,ref);
    if (!measurement) throw new Error('The selected PDF measurement is unavailable in the initial model view.');
    const entries={...measurement.entries};
    if (suffix) entries.UT=Buffer.from(encodePdfTextStringHex(suffix),'hex').toString('latin1');
    else delete entries.UT;
    return {objects:[{ref,value:pdfDict(entries)}]};
}
