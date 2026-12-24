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
import { itemAt } from '@mokrew/contracts/field-values';
import {pdfClassic3dPlacementAvailable,selectPdfRichMediaView} from '../document/pdfRichMediaLegacy.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import type {PdfDocumentModel} from '../document/pdfDocumentModel.js';
import {pdfStructureRefKey,pdfStructureStringValue} from '../document/pdfDocumentStructureHelpers.js';
import {pdfNameValue} from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import {isPdfRef} from '@mokrew/document/pdf/syntax/pdfValues';
import { resolvedPdfDict, resolvePdfArray } from './pdfSessionMutationValues.js';
import { pdfDict, pdfName } from '@mokrew/document/pdf/syntax/pdfObjectValues';

export function planPdfRichMediaInitialView(model:PdfDocumentModel,command:{
    annotationId:string; pageNumber:number; viewRef:string;
}) {
    const found=selectPdfRichMediaView(model,command.pageNumber,command.annotationId,command.viewRef);
    if (!found || found.selected === undefined || !isPdfRef(found.annotRef)) throw new RangeError('Choose a view owned by the selected rich media annotation.');
    const {annotation,annotRef,selected}=found;
    const settings=resolvedPdfDict(model,annotation.entries.RichMediaSettings);
    const activation=resolvedPdfDict(model,settings?.entries.Activation);
    const next=pdfDict({Condition:pdfName('XA'),...activation?.entries,View:selected});
    return {objects:[{ref:annotRef,value:pdfDict({...annotation.entries,
        RichMediaSettings:pdfDict({...settings?.entries,Activation:next}),
    })}]};
}

export function planPdfClassic3dPlacement(model:PdfDocumentModel,command:{
    annotationId:string; pageNumber:number; style:'Embedded'|'Windowed';
}) {
    const {annotationId,pageNumber,style}=command;
    if (!pdfClassic3dPlacementAvailable(model) || (style!=='Embedded' && style!=='Windowed')) {
        throw new RangeError('Invalid PDF 3D preview placement.');
    }
    const {ref,annotation}=classicAnnotation(model,annotationId,pageNumber);
    const activation=resolvedPdfDict(model,annotation.entries['3DA']);
    return {objects:[{ref,value:pdfDict({...annotation.entries,
        '3DA':pdfDict({...activation?.entries,Style:pdfName(style)}),
    })}]};
}

function classicAnnotation(model:PdfDocumentModel,annotationId:string,pageNumber:number) {
    if (!Number.isSafeInteger(pageNumber) || pageNumber<1) throw new RangeError('Invalid PDF annotation page.');
    const page=model.getPages()[pageNumber-1];
    const ref=resolvePdfArray(model,page?.dict.entries.Annots)
        .find(value=>isPdfRef(value) && 'annot:'+pdfStructureRefKey(value)===annotationId);
    const annotation=resolvedPdfDict(model,ref);
    if (!isPdfRef(ref) || !annotation || pdfNameValue(model.resolve(annotation.entries.Subtype))!=='3D') {
        throw new RangeError('Choose a classic 3D annotation on the selected PDF page.');
    }
    return {ref,annotation};
}

export function planPdfClassic3dNodeVisibility(model:PdfDocumentModel,command:{
    annotationId:string; pageNumber:number; nodeName:string; visible:boolean;
}) {
    const {annotationId,pageNumber,nodeName,visible}=command;
    if (Number(effectivePdfVersion(model))<1.7 || typeof visible!=='boolean'
        || typeof nodeName!=='string' || !nodeName || nodeName.length>4096) {
        throw new RangeError('Invalid PDF 3D node visibility.');
    }
    const {ref,annotation}=classicAnnotation(model,annotationId,pageNumber);
    const view=resolvedPdfDict(model,annotation.entries['3DV']);
    if (!view) throw new RangeError('Choose an explicit initial 3D view.');
    const nodes=resolvePdfArray(model,view.entries.NA);
    const matches=nodes.flatMap((value,index)=>{
        const node=resolvedPdfDict(model,value);
        return node && pdfStructureStringValue(model.resolve(node.entries.N))===nodeName ? [{node,index}] : [];
    });
    if (matches.length!==1) throw new RangeError('The 3D node name must identify one node in the selected view.');
    const {node,index}=itemAt(matches, 0);
    const updated=[...nodes];
    updated[index]=pdfDict({...node.entries,V:visible});
    return {objects:[{ref,value:pdfDict({...annotation.entries,
        '3DV':pdfDict({...view.entries,NA:updated}),
    })}]};
}
