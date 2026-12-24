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
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { pdfExtensionDeclarations } from './pdfDocumentHeader.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { extractPdfAcroFormFields } from './pdfAcroformStructure.js';
import { locatePdfSignatures } from './pdfSignatureDeclarations.js';
import { readPdfValidationStore } from './pdfSignatureValidationStore.js';
import { inspectPdfSignatureReference } from './pdfSignatureReferences.js';
import { describePdfDate } from '../syntax/pdfDate.js';
import { type PdfValue,isPdfRef,isPdfDict,isPdfName,isPdfStream,objectKey } from '@mokrew/document/pdf/syntax/pdfValues';

type Problem={owner:string;field:string;reason:string};
const name=(v:PdfValue | undefined)=>isPdfName(v)?v.value:undefined;
const reference=(v:PdfValue | undefined)=>isPdfRef(v)?objectKey(v.objectNumber,v.generationNumber):undefined;

export function inspectPdfFormConstraints(model:PdfDocumentModel) {
    const version=Number(effectivePdfVersion(model));
    const ext=pdfExtensionDeclarations(model);
    const adbe=version>=2 || ext.some(x=>x.versionMatches && x.baseVersion==='1.7' && x.prefix==='ADBE' && (x.level ?? 0)>=3);
    const pades=ext.some(x=>x.versionMatches && x.baseVersion==='1.7' && x.prefix==='ESIC' && (x.level ?? 0)>=1);
    const extendedDigests=ext.some(x=>x.versionMatches && x.revisionMatches && x.prefix==='ISO_' && x.level===32001);
    const resolve=(v:PdfValue | undefined)=>model.resolve(v);
    const issues:Problem[]=[];
    const ignored:{owner:string;field:string}[]=[];
    const references:ReturnType<typeof inspectPdfSignatureReference>[]=[];
    const fail=(owner:string,field:string,reason:string)=>issues.push({owner,field,reason});
    function lock(owner:string,e:Record<string, PdfValue>,prefix:string) {
        const action=name(resolve(e.Action));
        const fields=resolve(e.Fields);
        if (action!=='All' && action!=='Include' && action!=='Exclude') fail(owner,prefix+'Action','action');
        if (fields==null) {
            if (action==='Include' || action==='Exclude') fail(owner,prefix+'Fields','missing-required');
        } else if (!Array.isArray(fields) || fields.some(item=>typeof resolve(item)!=='string')) {
            fail(owner,prefix+'Fields','text-array');
        }
    }
    for (const field of extractPdfAcroFormFields(model)) {
        if (!field.ref) continue;
        const owner=field.ref.replace(':',' ');
        const value=model.objects.get(owner)?.value;
        if (!isPdfDict(value)) continue;
        const entries=value.entries;
        if (field.type==='Btn' && ((field.flags ?? 0)&65536)) {
            for (const key of ['V','DV']) if (entries[key]!=null) {
                if (!isPdfName(resolve(entries[key]))) fail(owner,key,'name');
                ignored.push({owner,field:key});
            }
        }
        if (field.type==='Ch' && entries.AA!=null) {
            const actions=resolve(entries.AA);
            if (!isPdfDict(actions)) fail(owner,'AA','type');
            else for (const key of ['K','F','V','C']) if (actions.entries[key]!=null) {
                const action=resolve(actions.entries[key]);
                if (!isPdfDict(action) || !isPdfName(resolve(action.entries.S))) fail(owner,'AA/'+key,'action');
            }
        }
        if (field.type!=='Sig') continue;
        for (const key of ['V','DV']) if (entries[key]!=null) {
            const target=resolve(entries[key]);
            if (!isPdfDict(target)) fail(owner,key,'signature');
            else {
                const subtype=name(resolve(target.entries.Type));
                if (target.entries.Type!=null && subtype!=='Sig' && subtype!=='DocTimeStamp') fail(owner,key,'signature');
                if (subtype==='DocTimeStamp' && version<1.7) fail(owner,key,'version');
                if (!isPdfName(resolve(target.entries.Filter))) fail(owner,key+'/Filter','missing-required');
            }
        }
        if (entries.Kids!=null) {
            const kids=resolve(entries.Kids);
            if (!Array.isArray(kids)) fail(owner,'Kids','type');
            else {
                const seen=new Set<string>();
                for (const kid of kids) {
                    const key=reference(kid);
                    const target=resolve(kid);
                    if (!key || !isPdfDict(target) || reference(target.entries.Parent)!==owner || key===owner || seen.has(key))
                        fail(owner,'Kids','ownership');
                    if (key) seen.add(key);
                }
            }
        }
        const rule=resolve(entries.Lock);
        if (isPdfDict(rule)) {
            const id=reference(entries.Lock)??owner;
            lock(id,rule.entries,'Lock/');
            if (rule.entries.P!=null) {
                if (!adbe) fail(id,'Lock/P','version');
                else if (![1,2,3].some(permission => permission === resolve(rule.entries.P))) fail(id,'Lock/P','permission');
            }
        }
        const seed=resolve(entries.SV);
        if (isPdfDict(seed) && seed.entries.LockDocument!=null) {
            const id=reference(entries.SV)??owner;
            if (!adbe) fail(id,'SV/LockDocument','version');
            else if (!['true','false','auto'].includes(name(resolve(seed.entries.LockDocument)) ?? ''))
                fail(id,'SV/LockDocument','mode');
        }
    }
    for (const {key,value} of locatePdfSignatures(model)) {
        const array=resolve(value?.entries.Reference);
        if (!Array.isArray(array)) continue;
        for (const [index,ref] of array.entries()) {
            const owner=key??'Signature';
            const item=resolve(ref);
            const path='Reference/'+index+'/';
            const origin=model.objectSources.get(reference(ref)??owner);
            const source=origin && 'objectSpan' in origin ? origin.objectSpan : undefined;
            const detail=inspectPdfSignatureReference({version,resolve,bytes:model.originalBytes,extendedDigests,...(source !== undefined && { source })},item);
            for (const issue of detail.issues) fail(owner,path+issue.field,issue.reason);
            references.push(detail);
            if (detail.method==='FieldMDP') {
                const parameters=isPdfDict(item) ? resolve(item.entries.TransformParams) : undefined;
                if (!isPdfDict(parameters)) fail(owner,path+'TransformParams','type');
                else lock(owner,parameters.entries,path+'TransformParams/');
            }
        }
    }
    const dss=resolve(model.catalog.entries.DSS);
    const vri=isPdfDict(dss)?resolve(dss.entries.VRI):undefined;
    if (isPdfDict(vri)) {
        const store=readPdfValidationStore(model);
        for (const [key,pointer] of Object.entries(vri.entries)) {
            const row=resolve(pointer);
            if (!isPdfDict(row)) continue;
            const owner=reference(pointer)??key;
            const {TU,TS}=row.entries;
            if (version<2 && !pades && (TU!=null || TS!=null)) fail(owner,'VRI','version');
            if (TU!=null && TS!=null) fail(owner,'TS','time-conflict');
            if (TU!=null && describePdfDate(resolve(TU)).state!=='valid') fail(owner,'TU','date');
            if (TS!=null) {
                if (!isPdfRef(TS) || !isPdfStream(resolve(TS))) fail(owner,'TS','stream');
                else if (!store?.vri.some(item=>item.key===key && item.timestamp)) fail(owner,'TS','time-token');
            }
        }
    }
    return {version,adbe,pades,extendedDigests,issues,ignored,references};
}

export function checkPdfFormConstraints(model:PdfDocumentModel) {
    const [detail]=inspectPdfFormConstraints(model).issues;
    if (detail) throw Object.assign(new Error('Invalid PDF form field /'+detail.field),
        {code:'pdf-form.'+detail.reason,detail});
}
