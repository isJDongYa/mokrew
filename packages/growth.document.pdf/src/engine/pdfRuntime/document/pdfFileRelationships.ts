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
import { type PdfValue, isPdfRef,isPdfStream} from '@mokrew/document/pdf/syntax/pdfValues';
import {pdfNameValue} from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import {collectPdfNameTree,pdfStructureResolvedDict} from './pdfDocumentStructureHelpers.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import {hasPdf17AdobeExtensionLevel3} from './pdfAttachmentCollection.js';
import type {PdfDocumentModel} from './pdfDocumentModel.js';

const standard=new Set(['Source','Data','Alternative','Supplement','Unspecified']);
const newer=new Set(['FormData','Schema']);

// Determine the role from the actual associated files and embedded-files
// name tree. Testing View first would mask a missing View in a wrapper.
export function pdfWrapperFiles(model:PdfDocumentModel) {
    if(Number(effectivePdfVersion(model))<2)return [];
    const af=model.resolve(model.catalog.entries.AF);
    if(!Array.isArray(af))return [];
    const payloads=new Set<unknown>();
    for(const v of af){
        const spec=pdfStructureResolvedDict(model,v);
        if(spec&&pdfNameValue(model.resolve(spec.entries.AFRelationship))==='EncryptedPayload')
            payloads.add(spec);
    }
    if(!payloads.size)return [];
    const names=pdfStructureResolvedDict(model,model.catalog.entries.Names);
    return collectPdfNameTree(model,names?.entries.EmbeddedFiles,true).entries
        .filter(r=>payloads.has(model.resolve(r.value))).map(r=>r.name);
}

export function validPdfCollectionMember(model:PdfDocumentModel,container:Record<string, PdfValue>,
    key:string,value:PdfValue | undefined,payloads:string[]) {
    const version=Number(effectivePdfVersion(model));
    if(key==='D'){
        if(typeof value!=='string')return false;
        if(payloads.length)return payloads.includes(value);
        const names=pdfStructureResolvedDict(model,model.catalog.entries.Names);
        const embedded=collectPdfNameTree(model,names?.entries.EmbeddedFiles,true);
        return !embedded.diagnostics?.length && embedded.entries.some(item=>item.name===value);
    }
    const view=pdfNameValue(value);
    if(payloads.length)return view==='H';
    if(view==='C')return !!pdfStructureResolvedDict(model,container.Navigator) &&
        (version>=2||hasPdf17AdobeExtensionLevel3(model));
    return view==='D'||view==='T'||view==='H';
}

export function validPdfRelatedStreams(model:PdfDocumentModel,files:PdfValue | undefined){
    const spec=pdfStructureResolvedDict(model,files);
    if(!spec)return false;
    const names=['F','UF'].filter(n=>spec.entries[n]!=null);
    return names.length>0 && names.every(n=>{
        const link=spec.entries[n],stream=model.resolve(link);
        return isPdfRef(link)&&isPdfStream(stream);
    });
}

export function validPdfAssociation(model:PdfDocumentModel,container:Record<string, PdfValue>,value:PdfValue | undefined){
    const role=pdfNameValue(value);
    if(!role)return false;
    if(standard.has(role))return true;
    if(role==='C2PA_Manifest') {
        // File association only. This does not authenticate any manifest.
        const ef=pdfStructureResolvedDict(model,container.EF);
        const embedded=model.resolve(ef?.entries.UF??ef?.entries.F);
        return isPdfStream(embedded) && (pdfNameValue(model.resolve(container.Subtype))==='application/c2pa' ||
            pdfNameValue(model.resolve(embedded.dict.entries.Subtype))==='application/c2pa');
    }
    if(Number(effectivePdfVersion(model))<2)return false;
    if(role==='EncryptedPayload'){
        const ep=pdfStructureResolvedDict(model,container.EP);
        return !!ep&&!!pdfNameValue(model.resolve(ep.entries.Subtype));
    }
    return newer.has(role);
}
