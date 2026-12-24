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
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import type {parsePdfDocumentModel} from '../document/pdfDocumentModel.js';
import {pdfStructureRefKey} from '../document/pdfDocumentStructureHelpers.js';
import {pdfNameValue} from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import {isPdfRef,isPdfStream} from '@mokrew/document/pdf/syntax/pdfValues';
import { resolvedPdfDict, resolvePdfArray } from './pdfSessionMutationValues.js';
import { pdfDict } from '@mokrew/document/pdf/syntax/pdfObjectValues';

type PdfModel = ReturnType<typeof parsePdfDocumentModel>;

export function planPdfModelAnimationSpeed(model:PdfModel,command:{
    pageNumber:number; annotationId:string; speed:number;
}) {
    const {pageNumber,annotationId,speed}=command;
    if (Number(effectivePdfVersion(model))<1.7 || !Number.isSafeInteger(pageNumber) || pageNumber<1
        || !Number.isFinite(speed) || speed<=0) throw new RangeError('Choose a model annotation and a positive playback speed.');
    const page=model.getPages()[pageNumber-1];
    const annotationRef=resolvePdfArray(model,page?.dict.entries.Annots)
        .find(ref=>isPdfRef(ref) && 'annot:'+pdfStructureRefKey(ref)===annotationId);
    if (!isPdfRef(annotationRef)) throw new Error('The selected PDF annotation has no supported model animation.');
    const annotation=resolvedPdfDict(model,annotationRef);
    if (annotation && pdfNameValue(model.resolve(annotation.entries.Subtype))==='3D') {
        const source=annotation.entries['3DD'];
        const resolved=model.resolve(source);
        const streamRef=isPdfStream(resolved) ? source : resolvedPdfDict(model,source)?.entries['3DD'];
        const stream=model.resolve(streamRef);
        const animation=isPdfStream(stream) ? resolvedPdfDict(model,stream.dict.entries.AN) : undefined;
        const mode=pdfNameValue(model.resolve(animation?.entries.Subtype));
        if (!isPdfRef(streamRef) || !isPdfStream(stream) || !animation || (mode!=='Linear' && mode!=='Oscillating')
            || pdfNameValue(model.resolve(stream.dict.entries.Subtype))!=='U3D') {
            throw new Error('The selected classic PDF annotation has no supported model animation.');
        }
        return {objects:[{ref:streamRef,value:{...stream,
            dict:pdfDict({...stream.dict.entries,AN:pdfDict({...animation.entries,TM:speed})}),
        }}]};
    }
    const settings=resolvedPdfDict(model,annotation?.entries.RichMediaSettings);
    const activation=resolvedPdfDict(model,settings?.entries.Activation);
    const animation=resolvedPdfDict(model,activation?.entries.Animation);
    const mode=pdfNameValue(model.resolve(animation?.entries.Subtype));
    if (!annotation || !settings || !activation || !animation || (mode!=='Linear' && mode!=='Oscillating')
        || pdfNameValue(model.resolve(annotation.entries.Subtype))!=='RichMedia') {
        throw new Error('The selected PDF annotation has no supported model animation.');
    }
    const revisedAnimation=pdfDict({...animation.entries,Speed:speed});
    const revisedActivation=pdfDict({...activation.entries,Animation:revisedAnimation});
    const revisedSettings=pdfDict({...settings.entries,Activation:revisedActivation});
    return {objects:[{ref:annotationRef,value:pdfDict({...annotation.entries,RichMediaSettings:revisedSettings})}]};
}
