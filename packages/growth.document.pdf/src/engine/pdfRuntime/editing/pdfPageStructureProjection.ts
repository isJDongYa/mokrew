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
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { parsePdfDocumentModel } from '../document/pdfDocumentModel.js';
import { collectPdfNumberTree } from '../document/pdfCatalogResources.js';
import { collectPdfNameTree } from '../document/pdfDocumentStructureHelpers.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfRef, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfDict, pdfName, pdfRef } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import { isDeepStrictEqual } from 'node:util';

type Model=ReturnType<typeof parsePdfDocumentModel>;
type Page=ReturnType<Model['getPages']>[number];
type Entries=Record<string,PdfValue>;
type Ref=ReturnType<typeof pdfRef>;
type Dictionary=ReturnType<typeof pdfDict>;
type Write=(ref:Ref,value:PdfValue)=>void;
function key(ref:unknown) {
    if(!isPdfRef(ref))throw new Error('结构标签的关联对象必须可定位。');
    return objectKey(ref.objectNumber,ref.generationNumber);
}
function dict(model:Model,ref:unknown) {
    const value=model.resolve(ref);
    if(!isPdfDict(value)) throw new Error('结构标签字典无效。');
    return value;
}
function kids(model:Model,value:PdfValue|undefined):PdfValue[]{
    const data=model.resolve(value);
    return Array.isArray(data)?data:value===undefined?[]:[value];
}
function parentPairs(model:Model,root:Entries) {
    const pairs=new Map<number,PdfValue>();
    for(const {key,value} of collectPdfNumberTree(model,root.ParentTree).entries){
        if(!Number.isSafeInteger(key)||key<0||pairs.has(key))throw new Error('结构父树包含重复或无效的键。');
        pairs.set(key,value);
    }
    return pairs;
}
function idPairs(model:Model,root:Entries) {
    const list=new Map<string,PdfValue>();
    for(const entry of collectPdfNameTree(model,root.IDTree,true).entries){
        if(list.has(entry.name))throw new Error('结构标签 ID 重复。');
        list.set(entry.name,entry.value);
    }
    return list;
}
const parentTree=(pairs:Map<number,PdfValue>)=>pdfDict({Nums:[...pairs].sort(([a],[b])=>a-b).flat()});
const idTree=(pairs:Map<string,PdfValue>)=>pdfDict({Names:[...pairs].sort(([a],[b])=>a<b?-1:a>b?1:0).flat()});

// A page may also be referenced by a destination or a structure attribute.
// Exempt only the standard /Pg owner edges handled by the tree walk below.
export function isTagPageEdge(model:Model,edge:{fromKey:string|null;path:(string|number)[]}) {
    if(edge.fromKey===null)return false;
    const node=model.objects.get(edge.fromKey)?.value;
    if(!isPdfDict(node)||edge.path.at(-1)!=='Pg')return false;
    const role=pdfNameValue(node.entries.Type);
    return ['StructElem','MCR','OBJR'].includes(role ?? '') && (edge.path.length===1||edge.path[0]==='K');
}

export function projectPageStructure(model:Model,removed:Page[]) {
    const rootRef=model.catalog.entries.StructTreeRoot;
    if(rootRef===undefined)return;
    if (!isPdfRef(rootRef)) throw new Error('结构标签的关联对象必须可定位。');
    const root=dict(model,rootRef).entries;
    const excluded=new Set(removed.map(p=>key(p.pageRef)));
    const missing=new Set<number>();
    for(const page of removed){
        const id=model.resolve(page.dict.entries.StructParents);
        if (typeof id==='number' && Number.isSafeInteger(id))missing.add(id);
        for(const annot of kids(model,page.dict.entries.Annots)){
            const value=model.resolve(annot);
            if (!isPdfDict(value)) continue;
            const parent=model.resolve(value.entries.StructParent);
            if (typeof parent==='number' && Number.isSafeInteger(parent))missing.add(parent);
        }
    }
    const parents=parentPairs(model,root),ids=idPairs(model,root);
    const changed=new Map<string,{ref:Ref;value:Dictionary}>();
    const dropped=new Set<string>(),visited=new Set<string>();
    function walk(raw:PdfValue,owner:PdfValue | undefined,depth:number):boolean {
        if(depth>128 || visited.size>100000)throw new Error('结构标签树超出支持范围。');
        const value=model.resolve(raw);
        if(Number.isSafeInteger(value))return !isPdfRef(owner)||!excluded.has(key(owner));
        const node=dict(model,raw).entries;
        const page=node.Pg??owner;
        const detached=isPdfRef(page)&&excluded.has(key(page));
        if(['MCR','OBJR'].includes(pdfNameValue(node.Type) ?? ''))return !detached;
        if (!isPdfRef(raw)) throw new Error('结构标签的关联对象必须可定位。');
        const id=key(raw);
        if(visited.has(id))throw new Error('结构标签包含循环或重复节点。');
        visited.add(id);
        const original=kids(model,node.K);
        const retained=original.filter(k=>walk(k,page,depth+1));
        if(!retained.length && (detached||original.length)){
            dropped.add(id);
            return false;
        }
        if (detached||retained.length!==original.length){
            const entries:Entries={...node,K:retained};
            if(detached)delete entries.Pg;
            changed.set(id,{ref:raw,value:pdfDict(entries)});
        }
        return true;
    }
    const branches=kids(model,root.K).filter(raw=>walk(raw,undefined,0));
    for(const k of missing)parents.delete(k);
    for(const [id,ref] of ids)if(dropped.has(key(ref)))ids.delete(id);
    for(const value of parents.values())for(const ref of kids(model,value)){
        if(ref!=null && dropped.has(key(ref)))throw new Error('保留的结构父树仍引用待移除的结构元素。');
    }
    const entries:Entries={...root,K:branches,ParentTree:parentTree(parents)};
    if(ids.size)entries.IDTree=idTree(ids);
    else delete entries.IDTree;
    return {rootRef,entries,parents,ids,branches,changed,dropped};
}

export function removePageStructures(model:Model,removed:Page[],put:Write){
    if (!removed.length || model.catalog.entries.StructTreeRoot===undefined)return;
    const plan=projectPageStructure(model,removed);
    if(!plan)return;
    for(const {ref,value} of plan.changed.values())put(ref,value);
    put(plan.rootRef,pdfDict(plan.entries));
}

type Copy=(value:PdfValue)=>PdfValue;
export function importPageStructures(model:Model,source:Model,position:number,pages:Map<string,Ref>,copies:Map<string,Ref>,next:()=>Ref) {
    if(source.catalog.entries.StructTreeRoot===undefined)return;
    const removed=source.getPages().filter((p:Page)=>!pages.has(key(p.pageRef)));
    const incoming=projectPageStructure(source,removed);
    if(!incoming?.branches.length)return;
    const projection=incoming;
    const prior=model.catalog.entries.StructTreeRoot;
    const candidate=prior===undefined?next():prior;
    if(!isPdfRef(candidate))throw new Error('目标结构根没有可写的对象引用。');
    const ref=candidate;
    const original:Entries=prior===undefined?{}:dict(model,ref).entries;
    const parents=parentPairs(model,original),ids=idPairs(model,original);
    const keyMap=new Map<number,number>();
    const ordinal=model.resolve(original.ParentTreeNextKey);
    let cursor=typeof ordinal==='number' && Number.isSafeInteger(ordinal) && ordinal>=0 ? ordinal : 0;
    for(const n of parents.keys())cursor=Math.max(cursor,n+1);
    for(const n of projection.parents.keys()){
        if(!Number.isSafeInteger(cursor+1))throw new Error('结构父树已超出支持范围。');
        keyMap.set(n,cursor++);
    }
    copies.set(key(projection.rootRef),ref);
    const aliases=new Map<string,string>();
    const reserved=new Set(ids.keys());
    for(const id of projection.ids.keys()){
        let alias=id;
        for(let n=2;reserved.has(alias)||alias!==id && projection.ids.has(alias);n++)alias=id+'-'+n;
        aliases.set(id,alias);
        reserved.add(alias);
    }
    function rewrite(entries:Entries){
        const out={...entries};
        for(const name of ['StructParents','StructParent'])if(out[name]!==undefined){
            const ordinal=source.resolve(out[name]);
            const updated=typeof ordinal==='number' ? keyMap.get(ordinal) : undefined;
            if(updated===undefined)throw new Error('结构标签缺少父树映射。');
            out[name]=updated;
        }
        if (pdfNameValue(source.resolve(out.Type))==='StructElem' && out.ID!==undefined){
            const id=source.resolve(out.ID);
            const mapped=typeof id==='string' ? aliases.get(id) : undefined;
            if(mapped===undefined)throw new Error('结构标签 ID 不在来源 ID 树中。');
            out.ID=mapped;
        }
        if (pdfNameValue(source.resolve(out.O))==='Table' && out.Headers!==undefined){
            out.Headers=kids(source,out.Headers).map(v=>{
                const name=source.resolve(v);
                const alias=typeof name==='string' ? aliases.get(name) : undefined;
                if(!alias)throw new Error('表头标签不在所选页面范围内。');
                return alias;
            });
        }
        return out;
    }
    function merge(catalog:Entries,copy:Copy,put:Write) {
        const merged:Entries={...original,Type:pdfName('StructTreeRoot')};
        const before=kids(model,original.K);
        const imported=projection.branches.map(item=>copy(item));
        merged.K=position===1?[...imported,...before]:[...before,...imported];
        for(const [n,value] of projection.parents){
            const translated=keyMap.get(n);
            if(translated===undefined)throw new Error('缺少导入页的父树映射。');
            parents.set(translated,copy(value));
        }
        merged.ParentTree=parentTree(parents);
        merged.ParentTreeNextKey=cursor;
        for(const [name,r] of projection.ids)ids.set(aliases.get(name) ?? name,copy(r));
        if(ids.size)merged.IDTree=idTree(ids);
        for(const name of ['RoleMap','ClassMap']){
            const src=projection.entries[name];
            if(src===undefined)continue;
            const mapping:Entries=original[name]===undefined?{}:{...dict(model,original[name]).entries};
            for (const [k,v] of Object.entries(dict(source,src).entries)){
                if(Object.hasOwn(mapping,k)){
                    if(!isDeepStrictEqual(model.resolve(mapping[k]),source.resolve(v)))throw new Error('结构标签映射冲突 '+k);
                } else mapping[k]=copy(v);
            }
            merged[name]=pdfDict(mapping);
        }
        for(const name of ['Namespaces','AF','PronunciationLexicon'])if(projection.entries[name]!==undefined){
            merged[name]=[...kids(model,original[name]),...kids(source,projection.entries[name]).map(v=>copy(v))];
        }
        put(ref,pdfDict(merged));
        catalog.StructTreeRoot=ref;
        const priorInfo=model.resolve(catalog.MarkInfo);
        catalog.MarkInfo=pdfDict({...isPdfDict(priorInfo)?priorInfo.entries:{},Marked:true});
        if(catalog.Lang===undefined && source.catalog.entries.Lang!==undefined)catalog.Lang=copy(source.catalog.entries.Lang);
    }
    return {rewrite,merge,changed:projection.changed,dropped:projection.dropped};
}
