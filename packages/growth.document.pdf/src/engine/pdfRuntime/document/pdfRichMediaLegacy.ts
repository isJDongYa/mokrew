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
import {decodePdfEmbeddedStreamData} from '../filters/pdfEmbeddedStreamData.js';
import {pdfNameValue,pdfNumericValue} from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { type PdfValue, isPdfRef,isPdfStream} from '@mokrew/document/pdf/syntax/pdfValues';
import {pdfStructureRefKey,pdfStructureResolvedArray,pdfStructureResolvedDict,pdfStructureStringValue} from './pdfDocumentStructureHelpers.js';
import {pdfAnnotationIsVisible} from './pdfAnnotationAppearanceResolver.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import type {PdfDocumentModel} from './pdfDocumentModel.js';

const field=(model:PdfDocumentModel,value:PdfValue | undefined,key:string)=>pdfStructureResolvedDict(model,value)?.entries[key];
const ref=(value:PdfValue | undefined)=>isPdfRef(value) ? pdfStructureRefKey(value) : undefined;
const name=(model:PdfDocumentModel,value:PdfValue | undefined)=>pdfNameValue(model.resolve(value));
const screenLimit=4_194_304;
const payloadLimit=32*1024;

export function hasAdobeRichMediaExtension(model:PdfDocumentModel) {
    const extensions=field(model,model.catalog,'Extensions');
    const declaration=field(model,extensions,'ADBE');
    const level=model.resolve(field(model,declaration,'ExtensionLevel'));
    return effectivePdfVersion(model)==='1.7' && name(model,field(model,declaration,'BaseVersion'))==='1.7'
        && Number.isSafeInteger(level) && Number(level)>=3;
}

export function pdfClassic3dPlacementAvailable(model:PdfDocumentModel) {
    return Number(effectivePdfVersion(model))>=2 || hasAdobeRichMediaExtension(model);
}

function stateStorage(model:PdfDocumentModel,value:PdfValue | undefined) {
    const resolved=model.resolve(value);
    if (typeof resolved==='string') return {type:'string',bytes:Buffer.byteLength(resolved,'latin1')};
    if (isPdfStream(resolved)) return {type:'stream',bytes:resolved.data.length};
    return undefined;
}

function flashVars(model:PdfDocumentModel,value:PdfValue | undefined) {
    let raw=model.resolve(value);
    if (isPdfStream(raw)) {
        try {
            if (raw.data.length>payloadLimit) return;
            raw=decodePdfEmbeddedStreamData(model.objects,raw,{limits:{maxDecodedBytes:payloadLimit}}).toString('latin1');
        } catch {
            return;
        }
    }
    if (typeof raw!=='string' || raw.length>payloadLimit) return;
    const text=pdfStructureStringValue(raw);
    if (typeof text!=='string') return;
    return [...new URLSearchParams(text)].slice(0,128).map(([name,value])=>({name,value}));
}

export function describePdfFlashParameters(model:PdfDocumentModel,value:PdfValue | undefined) {
    if (!pdfStructureResolvedDict(model,value)) return undefined;
    const cuePoints=pdfStructureResolvedArray(model,field(model,value,'CuePoints')).slice(0,128).flatMap((entry:PdfValue | undefined)=>{
        const label=pdfStructureStringValue(model.resolve(field(model,entry,'Name')));
        const timeMs=pdfNumericValue(model.resolve(field(model,entry,'Time')));
        const action=field(model,entry,'A');
        const actionType=name(model,field(model,action,'S'));
        if (typeof label!=='string' || !label || typeof timeMs!=='number' || timeMs<0 || !actionType) return [];
        return [{name:label,timeMs,kind:name(model,field(model,entry,'Subtype')),actionType}];
    });
    return {
        binding:name(model,field(model,value,'Binding')) ?? 'None',
        material:pdfStructureStringValue(model.resolve(field(model,value,'BindingMaterialName'))),
        variables:flashVars(model,field(model,value,'FlashVars')),
        settings:stateStorage(model,field(model,value,'Settings')),
        cuePoints,
    };
}

export function describePdfRichMediaViewStates(model:PdfDocumentModel,view:PdfValue | undefined,instances:Set<string>) {
    return pdfStructureResolvedArray(model,field(model,view,'Params')).slice(0,128)
        .flatMap((entry:PdfValue | undefined)=>describePdfRichMediaInstanceState(model,entry,instances) ?? []);
}

export function describePdfRichMediaInstanceState(model:PdfDocumentModel,value:PdfValue | undefined,instances:Set<string>) {
    const instance=ref(field(model,value,'Instance'));
    if (!instance || !instances.has(instance)) return undefined;
    const storage=stateStorage(model,field(model,value,'Data'));
    return storage ? {instanceRef:instance,...storage} : undefined;
}

export function selectPdfRichMediaView(model:PdfDocumentModel,pageNumber:number,annotationId:string,viewRef:string) {
    if (!Number.isSafeInteger(pageNumber) || pageNumber<1 || !/^annot:\d+:\d+$/u.test(annotationId)
        || !/^\d+:\d+$/u.test(viewRef) || effectivePdfVersion(model)!=='2.0' && !hasAdobeRichMediaExtension(model)) return;
    const page=model.getPages()[pageNumber-1];
    if (!page) return;
    const annotRef=pdfStructureResolvedArray(model,page.dict.entries.Annots).find((value:PdfValue | undefined)=>'annot:'+ref(value)===annotationId);
    const annotation=pdfStructureResolvedDict(model,annotRef);
    if (!annotation || name(model,annotation.entries.Subtype)!=='RichMedia' || !pdfAnnotationIsVisible(annotation,'View',model.objects)) return;
    const views=field(model,annotation, 'RichMediaContent');
    const selected=pdfStructureResolvedArray(model,field(model,views,'Views')).find((value:PdfValue | undefined)=>ref(value)===viewRef);
    const view=pdfStructureResolvedDict(model,selected);
    if (!view) return;
    return {annotRef,annotation,selected,view,resources:page.resources};
}

export function readPdfRichMediaViewSnapshot(model:PdfDocumentModel,page:number,annotationId:string,viewRef:string) {
    const selection=selectPdfRichMediaView(model,page,annotationId,viewRef);
    if (!selection) return;
    const image=model.resolve(selection.view.entries.Snapshot);
    if (!isPdfStream(image) || name(model,image.dict.entries.Subtype)!=='Image') return;
    const width=model.resolve(image.dict.entries.Width);
    const height=model.resolve(image.dict.entries.Height);
    if (typeof width!=='number' || typeof height!=='number' || !Number.isSafeInteger(width) || !Number.isSafeInteger(height)
        || width<=0 || height<=0 || width*height>screenLimit || image.data.length>16*1024*1024) return;
    const title=pdfStructureStringValue(model.resolve(selection.view.entries.XN));
    return {name:title,width,height,image,resources:selection.resources};
}
