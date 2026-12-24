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
import type { PdfDictValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
// ISO 32000-2 §12.3.2.3. Keep tagged destinations separate from their physical fallback.
import {pdfNameValue} from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import {isPdfRef} from '@mokrew/document/pdf/syntax/pdfValues';
import {collectPdfNameTree,pdfStructureRefKey,pdfStructureResolvedDict,pdfStructureResolvedValue,pdfStructureStringValue} from './pdfDocumentStructureHelpers.js';

const fitArity=new Map([['Fit',0],['FitB',0],['FitH',1],['FitV',1],['FitBH',1],['FitBV',1],['XYZ',3],['FitR',4]]);
const elementIds=new WeakMap<PdfDocumentModel,Map<string | undefined, PdfValue>>();

function embeddedElementById(document: PdfDocumentModel,id: string) {
    let cached=elementIds.get(document);
    if (!cached) {
        const root=pdfStructureResolvedDict(document,document.catalog.entries.StructTreeRoot);
        cached=new Map(collectPdfNameTree(document,root?.entries.IDTree).entries.map(entry=>[pdfStructureStringValue(entry.name),entry.value]));
        elementIds.set(document,cached);
    }
    return cached.get(id);
}

function tag(document: PdfDocumentModel,value: PdfValue | undefined) {
    const dict=pdfStructureResolvedDict(document,value);
    const type=pdfNameValue(pdfStructureResolvedValue(document,dict?.entries.Type));
    return dict && (type==='StructElem' || type===null && pdfNameValue(pdfStructureResolvedValue(document,dict.entries.S))) ? dict : undefined;
}

function elementPage(document: PdfDocumentModel,element: PdfDictValue,pageNumbers: ReadonlyMap<string, number>) {
    const seen=new Set<PdfDictValue>();
    const firstPage=(node: PdfDictValue | null)=>{
        const ref=node?.entries.Pg;
        const key=isPdfRef(ref) ? pdfStructureRefKey(ref) : undefined;
        const pageNumber=key ? pageNumbers.get(key) : undefined;
        return pageNumber && key ? {pageRef:key,pageNumber} : undefined;
    };
    function children(node: PdfDictValue | undefined, depth: number): ReturnType<typeof firstPage> {
        if (!node || seen.has(node) || depth>40 || seen.size>=4_096) return undefined;
        seen.add(node);
        const found=firstPage(node);
        if (found) return found;
        const childrenValue=pdfStructureResolvedValue(document,node.entries.K);
        const childrenList=Array.isArray(childrenValue) ? childrenValue : [node.entries.K];
        for (const child of childrenList) {
            const childDict=pdfStructureResolvedDict(document,child);
            const type=pdfNameValue(pdfStructureResolvedValue(document,childDict?.entries.Type));
            const childPage=type==='MCR' || type==='OBJR' ? firstPage(childDict) : children(tag(document,child),depth+1);
            if (childPage) return childPage;
        }
        return undefined;
    }
    const direct=children(element,0);
    if (direct) return direct;
    let parent=tag(document,element.entries.P);
    while (parent && !seen.has(parent) && seen.size<4_096) {
        const found=firstPage(parent);
        if (found) return found;
        seen.add(parent);
        parent=tag(document,parent.entries.P);
    }
    return undefined;
}

export function snapshotPdfStructureDestination(document: PdfDocumentModel,value: PdfValue | undefined,pageNumbers: ReadonlyMap<string, number> | undefined,remote=false):{elementId?:string;fit:string;parameters:(number|null)[];elementRef?:string;role?:string;pageRef?:string;pageNumber?:number}|undefined {
    const array=pdfStructureResolvedValue(document,value);
    if (!Array.isArray(array)) return undefined;
    const fit=pdfNameValue(pdfStructureResolvedValue(document,array[1]));
    if (!fit) return undefined;
    const arity=fitArity.get(fit);
    if (arity===undefined || array.length!==2+arity) return undefined;
    const parameters=array.slice(2).map(entry=>pdfStructureResolvedValue(document,entry));
    if (!parameters.every((entry):entry is number|null=>entry===null || typeof entry==='number' && Number.isFinite(entry))) return undefined;
    const head=pdfStructureResolvedValue(document,array[0]);
    const id=pdfStructureStringValue(head) ?? pdfNameValue(head);
    if (remote) return id ? {elementId:id,fit,parameters} : undefined;
    const pointer=id ? embeddedElementById(document,id) : array[0];
    const element=tag(document,pointer);
    if (!element && !id) return undefined;
    const ref=isPdfRef(pointer) ? pdfStructureRefKey(pointer) : undefined;
    const elementId=id ?? pdfStructureStringValue(pdfStructureResolvedValue(document,element?.entries.ID));
    const role=pdfNameValue(pdfStructureResolvedValue(document,element?.entries.S));
    return {fit,parameters,...(ref ? {elementRef:ref} : {}),...(elementId ? {elementId} : {}),...(role ? {role} : {}),
        ...(element && pageNumbers ? elementPage(document,element,pageNumbers) : {})};
}
