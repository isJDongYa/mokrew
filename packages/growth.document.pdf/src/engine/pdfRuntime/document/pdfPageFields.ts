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
import type { PdfPageModel, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfDictFromValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { describePdfDate } from '../syntax/pdfDate.js';
import { isPdfDict, isPdfName, isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfExtensionDeclarations } from './pdfDocumentHeader.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { readPdfDocumentContentStreamAst } from './pdfDocumentContentAst.js';
import { collectPdfNameTree } from './pdfDocumentStructureHelpers.js';
import { extractPdfLogicalStructure } from './pdfLogicalStructure.js';
import { extractPdfMetadata } from './pdfMetadataStructure.js';
import type { PdfDocumentModel } from './pdfDocumentModel.js';

type Finding={owner:string;field:string;code:string};
type Fail=(field:string,reason:string)=>void;
const refKey=(v:PdfValue | undefined)=>isPdfRef(v)?v.objectNumber+':'+v.generationNumber:undefined;
const type=(value:PdfValue|undefined)=>isPdfName(value)?value.value:undefined;

export function validPdfPageTabs(model:PdfDocumentModel,mode:string) {
    const version=Number(effectivePdfVersion(model));
    if (['R','C','S'].includes(mode)) return version>=1.5;
    if (!['A','W'].includes(mode)) return false;
    return version>=2 || version===1.7 && pdfExtensionDeclarations(model).some(ext=>
        ext.prefix==='ADBE' && ext.baseVersion==='1.7' && typeof ext.level==='number' && [3,5,8].includes(ext.level) &&
        ext.versionMatches && ext.revisionMatches!==false);
}

function templateEntries(model:PdfDocumentModel) {
    const names=pdfDictFromValue(model.resolve(model.catalog.entries.Names))?.entries;
    const entries=new Map<string,Set<string>>();
    const pages=new Set<string>();
    for (const field of ['Templates','Pages']) {
        const tree=names?.[field];
        if (tree==null) continue;
        for (const entry of collectPdfNameTree(model,tree).entries) {
            const ref=refKey(entry.value);
            const value=pdfDictFromValue(model.resolve(entry.value))?.entries;
            if (!ref || !value) continue;
            if (field==='Pages') {
                pages.add(ref);
                entries.set(entry.name,new Set<string>());
            } else if (type(model.resolve(value.Type))==='Template') {
                const contents=model.resolve(value.Contents);
                const parts=Array.isArray(contents)?contents:[value.Contents];
                entries.set(entry.name,new Set(parts.map(refKey).filter((key):key is string=>key!==undefined)));
            }
        }
    }
    return {entries,pages};
}

// Only page content streams own these MCIDs. Form XObjects have their own
// namespace even when invoked by a marked /Do in the page.
function pageTags(model:PdfDocumentModel,page:PdfPageModel,structure:ReturnType<typeof extractPdfLogicalStructure> | undefined,fail:Fail) {
    const key=model.resolve(page.dict.entries.StructParents);
    const pageRef=refKey(page.pageRef);
    const properties=model.resolve(page.resources?.entries.Properties);
    const active:boolean[]=[];
    const ids=new Set<number>();
    for (const stream of page.contents) {
        const ast=readPdfDocumentContentStreamAst(model,stream);
        if (ast.opaque) {fail('StructParents','unreadable-content');return;}
        for (const op of ast.nodes) {
            if (op.operator==='EMC') {active.pop();continue;}
            if (!['BDC','BMC','DP'].includes(op.operator)) continue;
            const [tag,raw]=op.operands;
            const ignored=type(tag)==='Artifact' || active.at(-1)===true;
            if (op.operator!=='DP') active.push(ignored);
            if (ignored || op.operator==='BMC') continue;
            const propertyName=type(raw);
            const props=propertyName!==undefined?model.resolve(pdfDictFromValue(properties)?.entries[propertyName]):raw;
            const mcid=model.resolve(pdfDictFromValue(props)?.entries.MCID);
            if (mcid==null) continue;
            if (typeof mcid!=='number' || !Number.isSafeInteger(mcid) || (mcid)<0 || ids.has(mcid)) fail('StructParents','invalid-mcid');
            else ids.add(mcid);
        }
    }
    if (!ids.size) return;
    if (key==null) return fail('StructParents','missing-required');
    const matches=structure?.parentTree?.entries.filter(e=>e.key===key)??[];
    if (matches.length!==1 || !matches[0]) return fail('StructParents','mapping');
    const slots=matches[0].slots??(matches[0].valueType==='array'?matches[0].elementRefs:undefined);
    const owners=new Map<number,string[]>();
    for (const node of structure?.elements??[]) {
        for (const kid of node.kids) if ((kid.kind==='marked-content'||kid.kind==='mcid') && kid.pageRef===pageRef && !kid.streamRef && ids.has(kid.mcid)) {
            const list=owners.get(kid.mcid)??[];
            if (node.ref) list.push(node.ref);
            owners.set(kid.mcid,list);
        }
    }
    for (const id of ids) {
        const refs=owners.get(id);
        if (refs?.length!==1 || refs[0]!==slots?.[id]) {fail('StructParents','owner');break;}
    }
}

// Optional deep preflight runs on the actual revision, including pending
// content and inherited attributes. Ordinary page opening stays lazy.
export function inspectPdfPageFields(model:PdfDocumentModel) {
    const issues:Finding[]=[];
    const report=(owner:string):Fail=>(field,reason)=>{issues.push({owner,field,code:'pdf-page.'+reason})};
    const read=(v:PdfValue|undefined)=>model.resolve(v);
    const version=Number(effectivePdfVersion(model));
    const templates=templateEntries(model);
    const structure=model.catalog.entries.StructTreeRoot!=null?extractPdfLogicalStructure(model):undefined;
    let associated=version>=2?true:undefined;
    const inspectAssets=(entries:Record<string, import('@mokrew/document/pdf/syntax/pdfValues').PdfValue>,fail:Fail)=>{
        if (entries.PieceInfo!=null) {
            if (!isPdfDict(read(entries.PieceInfo))) fail('PieceInfo','type');
            if (describePdfDate(read(entries.LastModified)).state!=='valid') fail('PieceInfo','last-modified');
        }
        if (entries.AF==null) return;
        associated??=version>=1.7 && extractPdfMetadata(model).declarations.some(item=>
            item.family==='PDF/A' && /^PDF\/A-3[abu]?$/iu.test(item.label??''));
        if (!associated) fail('AF','version');
        const files=read(entries.AF);
        if (!Array.isArray(files)) fail('AF','type');
        else for (const ref of files) {
            const spec=read(ref);
            if (!isPdfDict(spec) || type(read(spec.entries.Type))!=='Filespec' ||
                !isPdfName(read(spec.entries.AFRelationship))) fail('AF','file');
        }
    };
    for (const [id,node] of model.objects) {
        const stream=isPdfStream(node.value);
        const dict=isPdfStream(node.value)?node.value.dict:node.value;
        if (!isPdfDict(dict)) continue;
        const e=dict.entries;
        const role=type(read(e.Type));
        const address=id.replace(' ',':');
        const fail=report(address);
        if (stream) {
            if (type(read(e.Subtype))==='Form') inspectAssets(e,fail);
            continue;
        }
        if (role==='Template') {
            for (const k of ['Parent','B']) if (e[k]!=null) fail(k,'template');
        }
        if (role==='Pages' || role==='Page') {
            const rotate=read(e.Rotate);
            if (e.Rotate!=null && (typeof rotate!=='number' || !Number.isSafeInteger(rotate) || rotate%90!==0)) fail('Rotate','angle');
            if (e.Resources!=null && !isPdfDict(read(e.Resources))) fail('Resources','type');
            if (e.Hid!=null && typeof read(e.Hid)!=='boolean') fail('Hid','type');
            const box=read(e.MediaBox);
            if (e.MediaBox!=null && (!Array.isArray(box) || box.length!==4 ||
                !box.every(v=>Number.isFinite(read(v))))) fail('MediaBox','rectangle');
        }
    }
    for (const page of model.getPages()) {
        const e=page.dict.entries;
        const id=refKey(page.pageRef)??'page:'+page.pageNumber;
        const fail=report(id);
        inspectAssets(e,fail);
        if (e.B!=null) {
            const beads=read(e.B);
            if (!Array.isArray(beads)) fail('B','type');
            else if (beads.some(v=>v!=null && (!isPdfRef(v) || refKey(pdfDictFromValue(read(v))?.entries.P)!==id))) fail('B','owner');
        }
        if (e.Annots!=null) {
            const notes=read(e.Annots);
            if (!Array.isArray(notes)) fail('Annots','type');
            else if (notes.some(raw=>{
                const note=read(raw);
                return !isPdfDict(note) || !isPdfName(read(note.entries.Subtype)) ||
                    note.entries.P!=null && refKey(note.entries.P)!==id;
            })) fail('Annots','owner');
        }
        if (e.Tabs!=null && !validPdfPageTabs(model,type(read(e.Tabs))??'')) fail('Tabs','mode');
        const template=type(read(e.TemplateInstantiated));
        if (e.TemplateInstantiated!=null) {
            if (!template || !templates.entries.has(template)) fail('TemplateInstantiated','name');
        } else if (templates.entries.size) {
            const direct=read(e.Contents);
            const refs=new Set((Array.isArray(direct)?direct:[e.Contents]).map(refKey));
            if (templates.pages.has(id) || [...templates.entries.values()].some(parts=>parts.size &&
                [...parts].every(ref=>refs.has(ref)))) fail('TemplateInstantiated','missing-required');
        }
        const structParents=read(e.StructParents);
        if (e.StructParents!=null && (typeof structParents!=='number' || !Number.isSafeInteger(structParents) || structParents<0))
            fail('StructParents','value');
        else if (structure || e.StructParents!=null) pageTags(model,page,structure,fail);
    }
    return issues;
}

export function checkPdfPageFields(model:PdfDocumentModel) {
    const [detail]=inspectPdfPageFields(model);
    if (detail) throw Object.assign(new Error('Invalid PDF page field '+JSON.stringify(detail)),{code:detail.code,detail});
}
