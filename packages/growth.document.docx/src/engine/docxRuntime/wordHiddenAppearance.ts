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
import { cloneOoxmlNode, getOoxmlAttribute, OOXML_NAMESPACE, ooxmlName } from '@mokrew/document/opc/ooxml/index';
import type { NativeElement as Node } from './ast/wordNodes.js';

// Existing MS-ODRAWXML §2.3.1.4–8 slots. The source owns the extension
// URI and the dormant values. Do not synthesize a second private format.
const categories = ['fill','line','effects','scene3d','sp3d'] as const;
export type Property = typeof categories[number];
const names: Record<Property,readonly string[]> = {
    fill:['noFill','solidFill','gradFill','pattFill','blipFill','grpFill'],
    line:['ln'], effects:['effectLst','effectDag'], scene3d:['scene3d'], sp3d:['sp3d'],
};
const elements=(n:Node) => n.children.filter((c):c is Node=>c.kind==='element');
const supported=(ns:string)=>ns===OOXML_NAMESPACE.drawingml || ns===OOXML_NAMESPACE.strictDrawingml;
const key=(p:Property)=>'hidden'+p.slice(0,1).toUpperCase()+p.slice(1);
const compound=(p:Property)=>p==='line' || p==='scene3d' || p==='sp3d';
const known=(n:Node,ns:string,local:string)=>n.name.namespaceUri===ns && n.name.localName===local;
const direct=(n:Node,ns:string,local:string)=>elements(n).filter(child=>known(child,ns,local));
const namespace=(n:Node['attributes'][number])=>n.name.namespaceUri===OOXML_NAMESPACE.xmlns;
const validSlot=(node:Node,ns:string,p:Property)=>{
    const content=elements(node);
    switch(p) {
        case 'fill': case 'effects':
            return content.length===1 && content[0]?.name.namespaceUri===ns && names[p].includes(content[0].name.localName)
                && content[0].name.localName!=='noFill' && (p!=='effects'||elements(content[0]).length>0);
        case 'scene3d':return direct(node,ns,'camera').length===1 && direct(node,ns,'lightRig').length===1;
        case 'line':return !direct(node,ns,'noFill').length;
        case 'sp3d':return true;
    }
};
function find(properties:Node,property:Property) {
    const lists=elements(properties).filter(c=>supported(c.name.namespaceUri)&&c.name.localName==='extLst');
    if(lists.length!==1)return;
    const list=itemAt(lists, 0), ns=list.name.namespaceUri;
    const slots=direct(list,ns,'ext').flatMap(ext=>{
        const payload=elements(ext);
        return payload.length===1 && getOoxmlAttribute(ext,'','uri')?.trim() &&
            known(itemAt(payload, 0),OOXML_NAMESPACE.drawing2010,key(property)) ? payload : [];
    });
    const slot=slots[0];
    if(slots.length!==1 || !slot || !validSlot(slot,ns,property))return;
    const active=elements(properties).filter(c=>c.name.namespaceUri===ns && names[property].includes(c.name.localName));
    if(active.length>1)return;
    const current=active[0];
    const visible=!!current && current.name.localName!=='noFill' &&
        !(property==='line' && direct(current,ns,'noFill').length) &&
        !(property==='effects' && !elements(current).length);
    return {slot,current,visible,ns,prefix:list.name.prefix};
}
export function shapeVisibility(properties?:Node) {
    if(!properties || properties.name.namespaceUri!==OOXML_NAMESPACE.wordprocessingShape ||
        properties.name.localName!=='spPr')return;
    const state:Partial<Record<Property,boolean>>={};
    for(const p of categories) {
        const source=find(properties,p);
        if(source)state[p]=source.visible;
    }
    return Object.keys(state).length ? state : undefined;
}

// Keep this metadata out of the fallback picture search. In particular,
// an image cached inside hiddenFill must never replace the actual shape.
export function activeDrawingBlips(root:Node) {
    const blips:Node[]=[];
    function walk(n:Node) {
        for(const c of n.children) {
            if(c.kind!=='element') continue;
            if(c.name.namespaceUri===OOXML_NAMESPACE.drawing2010 && categories.some(p=>key(p)===c.name.localName)) continue;
            if(c.name.localName==='blip')blips.push(c);
            walk(c);
        }
    }
    walk(root);
    return blips;
}

export function changeShapeVisibility(shape:Node|undefined,request:{property:Property;visible:boolean}) {
    const property=request?.property;
    if(!categories.includes(property) || typeof request.visible!=='boolean')
        throw new TypeError('Choose a shape appearance property and visibility');
    if(!shape || !known(shape,OOXML_NAMESPACE.wordprocessingShape,'wsp'))
        throw new Error('Select one standalone DOCX shape');
    for(const nv of direct(shape,shape.name.namespaceUri,'cNvSpPr')) {
        if(elements(nv).some(c=>supported(c.name.namespaceUri) && c.name.localName==='spLocks' &&
            ['true','1'].includes(getOoxmlAttribute(c,'','noSelect') ?? '')))
            throw new Error('This DOCX shape cannot be selected');
    }
    const props=direct(shape,shape.name.namespaceUri,'spPr');
    const properties=props[0],source=properties && find(properties,property);
    if(props.length!==1 || !properties || !source)
        throw new Error('Missing or ambiguous DOCX hidden appearance record');
    const {slot,current,visible,ns,prefix}=source;
    if (direct(shape,shape.name.namespaceUri,'txbx').length)
        throw new Error('Select one standalone DOCX shape');
    if(visible===request.visible)throw new Error('DOCX shape appearance is already in this state');
    const node=(local:string,children:Node[]=[]):Node=>({kind:'element',name:ooxmlName(prefix,local,ns),attributes:[],children});
    let replacement:Node|undefined;
    if(request.visible) {
        replacement=compound(property)
            ? {...node(itemAt(names[property], 0)),attributes:slot.attributes.filter(a=>!namespace(a)).map(a=>({...a})),
                children:slot.children.map(n=>cloneOoxmlNode(n))}
            : cloneOoxmlNode(itemAt(elements(slot), 0));
    } else if(current) {
        if(compound(property)) {
            slot.attributes=[...slot.attributes.filter(namespace),...current.attributes.filter(a=>!namespace(a))];
            slot.children=current.children.map(n=>cloneOoxmlNode(n));
        } else {
            slot.children=[cloneOoxmlNode(current)];
        }
        if(property==='fill')replacement=node('noFill');
        if(property==='line')replacement=node('ln',[node('noFill')]);
        if(property==='effects')replacement=node('effectLst');
    }
    if(current)properties.children.splice(properties.children.indexOf(current),1,...(replacement?[replacement]:[]));
    else if(replacement) {
        const later=categories.slice(categories.indexOf(property)+1).flatMap(p=>names[p]);
        const i=properties.children.findIndex(n=>n.kind==='element' && n.name.namespaceUri===ns &&
            (n.name.localName==='extLst' || later.includes(n.name.localName)));
        properties.children.splice(i<0?properties.children.length:i,0,replacement);
    }
}
