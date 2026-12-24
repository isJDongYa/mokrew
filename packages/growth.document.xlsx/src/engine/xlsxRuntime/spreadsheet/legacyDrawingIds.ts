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
import type { OoxmlElementSource } from '@mokrew/document/opc/ooxml/index';
import { isDeepStrictEqual } from 'node:util';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, findOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlName,
    setOoxmlAttribute, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { readXlsxPackageGraph, readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { EXCEL_VML_NAMESPACE as excel, OFFICE_VML_NAMESPACE as office, VML_NAMESPACE as vml, getXlsxVmlShapeId } from './comments.js';
import { controlSources, editableFormTypes, propertyNamespace } from './controlProperties.js';
import { selectedXlsxVmlShapes } from './legacyDrawingValidation.js';
import type { XmlElement } from './xmlMappedFields.js';

type Entries = Map<string, Uint8Array>;
const attr=(node:XmlElement,key:string,uri='')=>getOoxmlAttribute(node,uri,key);
const set=(node:XmlElement,key:string,value:string)=>setOoxmlAttribute(node,ooxmlName('',key,''),value);
const vmlId=(number:number)=>'_x0000_s'+number;
const numberOf=(spid?:string)=>Number(/^_x0000_s([1-9]\d*)$/u.exec(spid??'')?.[1]);
const vmlRole=ns.relationshipAttributes+'/vmlDrawing';
const drawingRole=ns.relationshipAttributes+'/drawing';
const passiveTypes=new Set(Object.values(editableFormTypes).map(kind=>kind.toLowerCase()));

// [MS-OI29500] §2.1.1335. One worksheet owns the whole cluster, including
// unused numbers. A note and a control on different sheets cannot share it.
const size=1024, limit=268435456;
const cluster=(id:number)=>Number.isInteger(id)&&id>size&&id<=limit?Math.floor((id-1)/size):0;
function declared(map:XmlElement) {
    return (attr(map,'data')??'').split(',').map(Number).filter(k=>Number.isInteger(k)&&k>0&&k<limit/size);
}
function layout(v:string,o:string,data:string) {
    const node=(key:string):XmlElement=>({kind:'element',name:ooxmlName(o,key,office),
        attributes:[{name:ooxmlName(v,'ext',vml),value:'edit'}],children:[]});
    const result=node('shapelayout'),map=node('idmap');
    set(map,'data',data);
    result.children.push(map);
    return result;
}
export function isGeneratedIdMap(node:XmlElement) {
    if(node.kind!=='element'||node.name.namespaceUri!==office||node.name.localName!=='shapelayout')return false;
    const map=firstOoxmlElement(node,office,'idmap');
    const data=map&&declared(map).join(',');
    return !!data&&isDeepStrictEqual(node,layout('v','o',data));
}
export function scopedPrefix(root:XmlElement, namespace:string, wanted:string) {
    const existing=root.attributes.find(item=>item.name.prefix==='xmlns' && item.value===namespace);
    if(existing) return existing.name.localName;
    let prefix=wanted;
    while(root.attributes.some(item=>item.name.namespaceUri===ns.xmlns && item.name.localName===prefix)) prefix+='x';
    setOoxmlAttribute(root,ooxmlName('xmlns',prefix,ns.xmlns),namespace);
    return prefix;
}
function writeMap(root:XmlElement,groups:Set<number>,copy:boolean) {
    const data=[...groups].join(',');
    const layouts=childOoxmlElements(root,office,'shapelayout');
    const maps=(layouts).flatMap((item:XmlElement)=>childOoxmlElements(item,office,'idmap'));
    if(layouts.length>1||maps.length>1)throw Error('绘图编号映射不明确，无法添加对象。');
    if(maps.length) {
        const current=attr(maps[0] as XmlElement,'data')??'';
        if(!copy&&current) {
            const before=new Set(declared(maps[0] as XmlElement));
            const added=[...groups].filter(group=>!before.has(group));
            if(added.length)set(maps[0] as XmlElement,'data',[current,...added].join(','));
        } else if(current!==data)set(maps[0] as XmlElement,'data',data);
        return;
    }
    const fresh=layout(scopedPrefix(root,vml,'v'),scopedPrefix(root,office,'o'),data);
    if(layouts.length)itemAt(layouts, 0).children.unshift(itemAt(fresh.children, 0));
    else root.children.unshift(fresh);
}

// Read actual relationship targets and staged ASTs. Sheet positions, sheetId
// and part suffixes can change independently of each other and of the IDs.
export function legacyIds(entries:Entries,sheetPart:string,part:string,root:XmlElement,copy=false) {
    const other=new Set<number>(),local=new Set<number>(),used=new Set<number>();
    const reserve=(id:number,here:boolean)=>{
        const key=cluster(id);
        if(!key)return;
        if(here)used.add(id);
        else other.add(key);
    };
    const scan=(tree:OoxmlElementSource,here:boolean)=>{
        visitOoxmlElements(tree,(item:XmlElement)=>{
            const {namespaceUri:uri,localName:name}=item.name;
            if(uri===office&&name==='idmap') {
                for(const block of declared(item))(here?local:other).add(block);
            } else if(uri===vml) {
                const id=numberOf(getXlsxVmlShapeId(item));
                if(here && cluster(id))local.add(cluster(id));
                reserve(id,here);
                reserve(numberOf(attr(item,'id')),here);
            } else if(uri===ns.drawing2010&&name==='compatExt')reserve(numberOf(attr(item,'spid')),here);
            else if(uri===ns.spreadsheetDrawing&&name==='cNvPr')reserve(Number(attr(item,'id')),here);
        });
    };
    const graph=readXlsxPackageGraph(entries);
    for(const set of graph.relationshipSets)for(const link of set.relationships) {
        if(link.targetMode!=='Internal'||(link.type!==vmlRole&&link.type!==drawingRole))continue;
        const target=link.resolvedTarget;
        if(target===part) {
            if(set.sourcePart!==sheetPart)throw Error('此绘图部件由多个工作表共用，不能单独添加对象。');
            continue;
        }
        if(entries.has(target))scan(readXlsxPartTree(entries,target),set.sourcePart===sheetPart);
    }
    scan(root,true);
    const sheet=readXlsxPartTree(entries,sheetPart);
    for(const name of ['control','oleObject'])for(const node of findOoxmlElements(sheet,ns.spreadsheetml,name))
        reserve(Number(attr(node,'shapeId')),true);
    if(copy) {
        for(const group of local)other.add(group);
        local.clear();
    }
    // A completely occupied cluster can also contain ordinary DrawingML
    // IDs. Never step over a boundary into someone else's cluster.
    const candidates=Array.from(local).filter(block=>!other.has(block));
    let next=1, cursor=0, end=0, written=0;
    return ()=>{
        while(true) {
            while(cursor<end) {
                const id=++cursor;
                if(used.has(id))continue;
                if(written!==local.size)writeMap(root,local,copy);
                written=local.size;
                return id;
            }
            let block=candidates.shift();
            if(!block) {
                while(other.has(next)||local.has(next))next++;
                if(next>=limit/size)throw Error('没有可用的工作表绘图编号。');
                block=next++;
                local.add(block);
            }
            cursor=block*size;
            end=cursor+size;
        }
    };
}

// Clone only the identities we can trace back to a note or a form host.
// Arbitrary shape names, other graphics and the source sheet are not IDs.
export function assignCopiedLegacyIds(entries:Entries,sheetPart:string,cloned:ReadonlySet<string>) {
    const profile=ns.spreadsheetml;
    const sheet=readXlsxPartTree(entries,sheetPart);
    const root=firstOoxmlElement(sheet,profile,'worksheet');
    const legacy=root&&firstOoxmlElement(root,profile,'legacyDrawing');
    if(!legacy)return;
    const links=readXlsxPackageGraph(entries).relationshipSets.find(set=>set.sourcePart===sheetPart)?.relationships;
    const target=(node:XmlElement,role:string)=>{
        const link=links?.find((rel:{id:string})=>rel.id===attr(node,'id',ns.relationshipAttributes));
        if(!link||link.type!==role||link.targetMode!=='Internal'||!cloned.has(link.resolvedTarget))
            throw Error('无法确认复制的绘图部件。');
        return link.resolvedTarget;
    };
    const part=target(legacy,vmlRole),doc=readXlsxPartTree(entries,part);
    const shapes=firstOoxmlElement(doc,'','xml');
    if (!shapes) throw new Error('Missing XLSX legacy drawing root');
    const records=controlSources(root).records;
    const controls=new Map(records.map(record=>[Number(attr(record,'shapeId')),record]));
    if(controls.size!==records.length)throw Error('复制的工作表中有重复的控件编号。');
    const drawing=firstOoxmlElement(root,profile,'drawing');
    const drawingPart=drawing&&target(drawing,drawingRole);
    const drawingTree=drawingPart&&readXlsxPartTree(entries,drawingPart);
    const props:XmlElement[]=(drawingTree?findOoxmlElements(drawingTree,ns.spreadsheetDrawing,'cNvPr'):[]);
    const byId=new Map<number,XmlElement|undefined>();
    for(const item of props) {
        const id=Number(attr(item,'id'));
        byId.set(id,byId.has(id)?undefined:item);
    }
    const next=legacyIds(entries,sheetPart,part,shapes,true);
    const changed=new Map<number,number>();
    let any=false;
    for(const shape of selectedXlsxVmlShapes(shapes)) {
        const client=firstOoxmlElement(shape,excel,'ClientData');
        const number=numberOf(getXlsxVmlShapeId(shape));
        if(!client||!cluster(number))continue;
        const kind=attr(client,'ObjectType')?.toLowerCase();
        const note=kind==='note';
        const record=controls.get(number);
        if(!note&&(!record||!kind||!passiveTypes.has(kind)))continue;
        if(note&&record||changed.has(number))throw Error('复制的工作表中有重复的绘图编号。');
        const id=next();
        if(record) {
            const settings=readXlsxPartTree(entries,target(record,ns.relationshipAttributes+'/ctrlProp'));
            const form=firstOoxmlElement(settings,propertyNamespace,'formControlPr');
            const host=byId.get(number);
            const compat=host?findOoxmlElements(host,ns.drawing2010,'compatExt'):[];
            if(!form||attr(form,'objectType')?.toLowerCase()!==kind||!host||
                compat.length!==1||attr(compat[0] as XmlElement,'spid')!==vmlId(number))
                throw Error('控件的工作表、图形和绘图编号不一致，无法安全复制。');
            set(record,'shapeId',String(id));
            set(host,'id',String(id));
            set(compat[0] as XmlElement,'spid',vmlId(id));
            changed.set(number,id);
        }
        if(attr(shape,'spid',office))setOoxmlAttribute(shape,ooxmlName('o','spid',office),vmlId(id));
        if(attr(shape,'id')===vmlId(number))set(shape,'id',vmlId(id));
        any=true;
    }
    if(!any)return;
    writeXlsxPartTree(entries,part,doc);
    if(changed.size && drawingTree && drawingPart) {
        for(const key of ['stCxn','endCxn'])for(const ref of findOoxmlElements(drawingTree,ns.drawingml,key)) {
            const value=changed.get(Number(attr(ref,'id')));
            if(value)set(ref,'id',String(value));
        }
        writeXlsxPartTree(entries,drawingPart,drawingTree);
        writeXlsxPartTree(entries,sheetPart,sheet);
    }
}
