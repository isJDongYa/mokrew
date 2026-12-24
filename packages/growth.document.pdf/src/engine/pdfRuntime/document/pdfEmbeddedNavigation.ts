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
import type { PdfDictValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { decodePdfStreamData } from '../filters/pdfFilters.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfAnnotationIsVisible } from './pdfAnnotationAppearanceResolver.js';
import { extractPdfDestinationSnapshot } from './pdfDestinationStructure.js';
import { parsePdfDocumentModel } from './pdfDocumentModel.js';
import {
    collectPdfNameTree, pdfStructureFirstStreamEntry, pdfStructureRefKey, pdfStructureResolvedDict, pdfStructureStringValue,
} from './pdfDocumentStructureHelpers.js';

type Model = ReturnType<typeof parsePdfDocumentModel>;
type Frame = { model:Model; name:string };
const maxPayload = 24 * 1024 * 1024;
const maxTargets = 8;

function pageAnnotations(document:Model, pageIndex:number) {
    const values=document.resolve(document.getPages()[pageIndex]?.dict.entries.Annots);
    return Array.isArray(values) ? values : [];
}

function namedPage(document:Model,value:PdfValue | undefined) {
    const destination=extractPdfDestinationSnapshot(document,value);
    return destination && 'pageNumber' in destination && typeof destination.pageNumber === 'number' && Number.isSafeInteger(destination.pageNumber)
        ? destination.pageNumber-1 : -1;
}

function relatedFile(document:Model, entries:Record<string, PdfValue>) {
    const name=document.resolve(entries.N);
    if (typeof name==='string' && entries.P===undefined && entries.A===undefined) {
        const names=pdfStructureResolvedDict(document,document.catalog.entries.Names);
        const entriesInTree=collectPdfNameTree(document,names?.entries.EmbeddedFiles).entries;
        const files=entriesInTree.filter(item=>item.name===name);
        return files.length===1 ? files[0]?.value : undefined;
    }
    if (entries.N!==undefined) return;
    const page=document.resolve(entries.P);
    const annotation=document.resolve(entries.A);
    const pageIndex=typeof page==='number' ? page : namedPage(document,page);
    if (!Number.isInteger(pageIndex) || pageIndex<0 || pageIndex>=document.getPages().length) return;
    const annotations=pageAnnotations(document,pageIndex);
    const candidates=typeof annotation==='string' ? annotations.filter(value=>{
        const resolved=document.resolve(value);
        return isPdfDict(resolved) && document.resolve(resolved.entries.NM)===annotation;
    }) : typeof annotation==='number' && Number.isInteger(annotation) && annotation>=0 ? [annotations[annotation]] : [];
    if (candidates.length!==1) return;
    const target=document.resolve(candidates[0]);
    if (isPdfDict(target) && pdfNameValue(document.resolve(target.entries.Subtype))==='FileAttachment') return target.entries.FS;
    return undefined;
}

function readChild(parent:Model, authored:PdfValue | undefined, remaining:number):Frame & { bytes:number } | undefined {
    const file=pdfStructureResolvedDict(parent,authored);
    const resource=pdfStructureFirstStreamEntry(parent,pdfStructureResolvedDict(parent,file?.entries.EF));
    if (!file || !resource || resource.stream.dict.entries.F!==undefined || resource.stream.data.length>remaining) return;
    const {stream}=resource;
    const bytes=Buffer.from(decodePdfStreamData(stream.data,stream.dict,{limits:{maxDecodedBytes:remaining}}));
    if (!bytes.subarray(0,1024).includes(Buffer.from('%PDF-'))) return;
    const model=parsePdfDocumentModel(bytes);
    if (model.security.encrypted) throw new Error('内嵌 PDF 需要单独授权打开。');
    const name=pdfStructureStringValue(parent.resolve(file.entries.UF ?? file.entries.F)) ?? 'PDF';
    return {model,name:name.split(/[\\/]/u).at(-1) || 'PDF',bytes:bytes.length};
}

export function resolvePdfEmbeddedNavigation(document:Model,pageNumber:number,annotationId:string) {
    if (!Number.isSafeInteger(pageNumber) || pageNumber<1 || pageNumber>document.getPages().length) return;
    const annotations=pageAnnotations(document,pageNumber-1);
    const source=annotations.find((value,index)=>annotationId==='annot:'+(isPdfRef(value) ? pdfStructureRefKey(value) : index+1));
    const annotation=document.resolve(source);
    if (!isPdfDict(annotation) || pdfNameValue(document.resolve(annotation.entries.Subtype))!=='Link'
      || !pdfAnnotationIsVisible(annotation,'View',document.objects)) return;
    const action=document.resolve(annotation.entries.A);
    if (!isPdfDict(action) || pdfNameValue(document.resolve(action.entries.S))!=='GoToE'
      || document.resolve(action.entries.F)!=null) return;
    const frames:Frame[]=[{model:document,name:'PDF'}];
    const visited=new Set<PdfDictValue>();
    let remaining=maxPayload;
    let target=action.entries.T;
    let depth=0;
    while (target!==undefined && target!==null) {
        const item=document.resolve(target);
        if (!isPdfDict(item) || visited.has(item) || depth++>=maxTargets) return;
        visited.add(item);
        const current=itemAt(frames,frames.length-1).model;
        const relation=pdfNameValue(document.resolve(item.entries.R));
        if (relation==='P') {
            if (frames.length===1 || ['N','P','A'].some(key=>item.entries[key]!==undefined)) return;
            frames.pop();
        } else if (relation==='C') {
            const address=Object.fromEntries(Object.entries(item.entries).map(([key,value])=>[key,document.resolve(value)]));
            const child=readChild(current,relatedFile(current,address),remaining);
            if (!child) return;
            remaining-=child.bytes;
            frames.push(child);
        } else return;
        target=item.entries.T;
    }
    if (!depth) return;
    const {model,name}=itemAt(frames,frames.length-1);
    const authored=document.resolve(action.entries.D);
    const destination=Array.isArray(authored) ? authored.map(value=>document.resolve(value)) : authored;
    const index=Array.isArray(destination) && typeof destination[0]==='number' ? destination[0] : namedPage(model,destination);
    const total=model.getPages().length;
    if (!Number.isSafeInteger(index) || index<0 || index>=total) return;
    return {model,name,page:index+1,total};
}
