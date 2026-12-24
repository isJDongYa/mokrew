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
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, cloneOoxmlNode, firstOoxmlElement, getOoxmlAttribute,
    ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { XLSX_DATA_VALIDATION_X14_NAMESPACE as x14, XLSX_DATA_VALIDATION_XM_NAMESPACE as xm } from './dataValidation.js';
import type { XmlElement as Node } from './xmlMappedFields.js';

const linkUri = '{B025F937-C7B1-47D3-B67F-A62EFF666E3E}';
const collectionUri = '{78C0D931-6437-407D-A8EE-F0AAD7539E65}';
const attr = (element:Node,key:string) => getOoxmlAttribute(element,undefined,key);
const set = (element:Node,key:string,value?:string) => setOoxmlAttribute(element,ooxmlName('',key,''),value);
const children = (node:Node,ns:string,key:string) => childOoxmlElements(node,ns,key);
const child = (node:Node,ns:string,key:string) => firstOoxmlElement(node,ns,key);
function requiredChild(node:Node,ns:string,key:string) {
    const element=child(node,ns,key);
    if (!element) throw new Error('Missing XLSX data bar '+key);
    return element;
}
const remove = (parent:Node,node:Node) => parent.children.splice(parent.children.indexOf(node),1);
const text = (node:Node) => node.children.map(item=>item.kind==='element'?'':item.value).join('').trim();
const element = (prefix:string,ns:string,key:string) => ooxmlElement(ooxmlName(prefix,key,ns));
function extension(owner:Node,uri:string) {
    const ns = owner.name.namespaceUri;
    const list = child(owner,ns,'extLst');
    const ext = list && children(list,ns,'ext').find(node=>attr(node,'uri')?.toUpperCase()===uri);
    return {list,ext};
}
function ensureExtension(owner:Node,uri:string) {
    const {prefix,namespaceUri:ns}=owner.name;
    let {list,ext}=extension(owner,uri);
    if (!list) owner.children.push(list=element(prefix,ns,'extLst'));
    if (!ext) {
        list.children.push(ext=element(prefix,ns,'ext'));
        set(ext,'uri',uri);
    }
    return ext;
}
type Binding = {id:string;list:Node;ext:Node;container:Node;group:Node;rule:Node;bar:Node;scope:Node;root:Node};
export type Threshold = {type:string; value?:string;greaterThanOrEqual?:boolean};
export type VisualColor = import('./styles.js').Color & {resolvedRgb?:string;rgb?:string};
export type Visual = {kind:string;gradient?:boolean;minLength?:number;maxLength?:number;showValue?:boolean;
    thresholds:readonly Threshold[];colors?:readonly VisualColor[];color?:VisualColor;
    iconSet?:string;percent?:boolean;reverse?:boolean};

// MS-XLSX §2.6.27. Only a priority-less data bar is an extension of a
// standard rule. A stand-alone x14 rule can use the same id independently.
export function linkedDataBars(root:Node,standalonePriorities?:Set<number>) {
    const {list,ext}=extension(root,collectionUri);
    const bars=new Map<string,Binding>();
    const container=ext && child(ext,x14,'conditionalFormattings');
    if (!list || !ext || !container) return bars;
    for (const group of children(container,x14,'conditionalFormatting')) {
        const scope=child(group,xm,'sqref');
        if (!scope) continue;
        for (const rule of children(group,x14,'cfRule')) {
            const priority=attr(rule,'priority');
            if (priority!==undefined) {
                if (Number.isSafeInteger(Number(priority)) && Number(priority)>0) standalonePriorities?.add(Number(priority));
                continue;
            }
            const id=attr(rule,'id')?.toUpperCase();
            const bar=child(rule,x14,'dataBar');
            if (id && bar && attr(rule,'type')==='dataBar')
                bars.set(id,{id,list,ext,container,group,rule,bar,scope,root});
        }
    }
    return bars;
}

export function dataBarBinding(rule:Node,bars:Map<string,Binding>) {
    if (!bars.size) return;
    const {ext}=extension(rule,linkUri);
    const marker=ext && child(ext,x14,'id');
    if (marker) return bars.get(text(marker).toUpperCase());
    return undefined;
}

export function effectiveDataBar(binding:Binding,visual:Visual) {
    const {bar}=binding;
    const minLength=Number(attr(bar,'minLength')??10);
    const maxLength=Number(attr(bar,'maxLength')??90);
    const thresholds=children(bar,x14,'cfvo').map(item=>{
        const type=attr(item,'type');
        const f=child(item,xm,'f');
        if (type==='autoMin' || type==='min') return Object.freeze({type:'min'});
        if (type==='autoMax' || type==='max') return Object.freeze({type:'max'});
        if (type && f && ['num','percent','percentile','formula'].includes(type))
            return Object.freeze({type,value:text(f)});
        return undefined;
    });
    // A malformed extension must not replace the usable fallback.
    if (!Number.isInteger(minLength) || !Number.isInteger(maxLength) || minLength<0 || maxLength>100 || minLength>maxLength
        || thresholds.length!==2 || !thresholds.every(t=>t!==undefined)) return visual;
    const solid=['0','false','off'].includes(attr(bar,'gradient')??'1');
    return Object.freeze({...visual,minLength,maxLength,...(solid&&{gradient:false}),showValue:!['0','false','off'].includes(attr(bar,'showValue')??'1'),
        thresholds:Object.freeze(thresholds)});
}

function duplicateGroup(binding:Binding) {
    const copy=cloneOoxmlNode(binding.group);
    for (const node of children(copy,x14,'cfRule')) {
        if (attr(node,'priority')!==undefined || attr(node,'id')?.toUpperCase()!==binding.id) remove(copy,node);
    }
    // A prefix used in the source group may belong to a sheet ancestor.
    for (const parent of [binding.container,binding.ext,binding.list,binding.root]) {
        for (const attribute of parent.attributes) if (attribute.name.namespaceUri===OOXML_NAMESPACE.xmlns &&
            !copy.attributes.some(item=>item.name.qualifiedName===attribute.name.qualifiedName)) {
            copy.attributes.push({...attribute});
        }
    }
    return copy;
}

export function detachDataBar(binding:Binding,base:Node) {
    const {root,list,ext,container,group,rule}=binding;
    remove(group,rule);
    if (!children(group,x14,'cfRule').length && !child(group,x14,'extLst')) remove(container,group);
    for (const [parent,node] of [[ext,container],[list,ext],[root,list]] as const) {
        if (!childOoxmlElements(node,undefined,undefined).length) remove(parent,node);
    }
    const link=extension(base,linkUri);
    if (link.list && link.ext) remove(link.list,link.ext);
}

export function writeLinkedDataBar(binding:Binding,root:Node,base:Node,ranges:readonly string[],previous:Visual,
    visual:Visual,copyId?:string) {
    let {group,rule,scope,bar}=binding;
    if (copyId || text(scope)!==ranges.join(' ') && children(group,x14,'cfRule').length>1) {
        const copy=duplicateGroup(binding);
        let destination=binding.container;
        if (copyId) {
            const ext=ensureExtension(root,collectionUri);
            const container=child(ext,x14,'conditionalFormattings');
            if (container) destination=container;
            else {
                destination=element('x14',x14,'conditionalFormattings');
                setOoxmlAttribute(destination,ooxmlName('xmlns','x14',OOXML_NAMESPACE.xmlns),x14);
                ext.children.push(destination);
            }
        } else remove(group,rule);
        destination.children.push(copy);
        group=copy;
        rule=requiredChild(group,x14,'cfRule');
        scope=requiredChild(group,xm,'sqref');
        bar=requiredChild(rule,x14,'dataBar');
    }
    if (copyId) {
        set(rule,'id',copyId);
        linkBase(base,copyId);
    }
    scope.children=[{kind:'text',value:ranges.join(' ')}];
    const min=visual.minLength??10, max=visual.maxLength??90;
    set(bar,'minLength',String(min));
    set(bar,'maxLength',String(max));
    set(bar,'showValue',visual.showValue===false?'0':undefined);
    if(visual.gradient!==previous.gradient)set(bar,'gradient',visual.gradient===false?'0':undefined);
    // MS-XLSX §2.6.30 requires 10/90 in the fallback for an extended 0/100.
    const fallback=requiredChild(base,base.name.namespaceUri,'dataBar');
    set(fallback,'minLength',String(min===0 && max===100?10:min));
    set(fallback,'maxLength',String(min===0 && max===100?90:max));
    const nodes=children(bar,x14,'cfvo');
    for (const [i,threshold] of visual.thresholds.entries()) {
        const node=nodes[i], old=previous.thresholds[i];
        if (!node || old?.type===threshold.type && old.value===threshold.value) continue;
        set(node,'type',threshold.type);
        const f=child(node,xm,'f');
        if (f) remove(node,f);
        if (threshold.value!==undefined && !['min','max'].includes(threshold.type)) {
            const value=element('xm',xm,'f');
            setOoxmlAttribute(value,ooxmlName('xmlns','xm',OOXML_NAMESPACE.xmlns),xm);
            value.children.push({kind:'text',value:threshold.value});
            node.children.unshift(value);
        }
    }
}


function linkBase(base:Node,id:string) {
    const marker=element('x14',x14,'id');
    setOoxmlAttribute(marker,ooxmlName('xmlns','x14',OOXML_NAMESPACE.xmlns),x14);
    marker.children.push({kind:'text',value:id});
    ensureExtension(base,linkUri).children.push(marker);
}

// A solid fill needs a linked extension. Readers without extension support
// still get a complete base rule with the same color, thresholds and range.
export function attachDataBar(root:Node,base:Node,ranges:readonly string[],visual:Visual,id:string) {
    const ext=ensureExtension(root,collectionUri);
    const container=child(ext,x14,'conditionalFormattings')??element('x14',x14,'conditionalFormattings');
    if(!ext.children.includes(container))ext.children.push(container);
    const group=element('x14',x14,'conditionalFormatting');
    setOoxmlAttribute(group,ooxmlName('xmlns','x14',OOXML_NAMESPACE.xmlns),x14);
    setOoxmlAttribute(group,ooxmlName('xmlns','xm',OOXML_NAMESPACE.xmlns),xm);
    if(container.name.prefix==='x14')
        setOoxmlAttribute(container,ooxmlName('xmlns','x14',OOXML_NAMESPACE.xmlns),x14);
    const rule=element('x14',x14,'cfRule'),scope=element('xm',xm,'sqref');
    set(rule,'type','dataBar');
    set(rule,'id',id);
    const bar=element('x14',x14,'dataBar');
    set(bar,'negativeBarColorSameAsPositive','1');
    set(bar,'axisPosition','none');
    for(const threshold of visual.thresholds){
        const bound=element('x14',x14,'cfvo');
        set(bound,'type',threshold.type);
        bar.children.push(bound);
    }
    rule.children.push(bar);
    group.children.push(rule,scope);
    container.children.push(group);
    linkBase(base,id);
    const list=requiredChild(root,root.name.namespaceUri,'extLst');
    writeLinkedDataBar({id,root,list,ext,container,group,rule,bar,scope},root,base,ranges,{kind:'dataBar',thresholds:[]},visual);
}
