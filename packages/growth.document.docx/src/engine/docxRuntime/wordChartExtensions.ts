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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { categorySlot, chartDisplayOption, formatExtensions, pointExtensions, type ValueLookup } from './wordChartPointExtensions.js';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { OOXML_NAMESPACE, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import type { NativeElement as Element } from './ast/wordNodes.js';

// MS-ODRAWXML §2.2.1. Keys are bounded to the active ChartML context. A
// caller can only address the declared local extensions listed below.
const c15 = 'http://schemas.microsoft.com/office/drawing/2012/chart';
const c14 = 'http://schemas.microsoft.com/office/drawing/2007/8/2/chart';
const c16 = 'http://schemas.microsoft.com/office/drawing/2014/chart';
const mc = OOXML_NAMESPACE.markupCompatibility;
const fields = new Map<string, string>();
function bind(uri: string, hosts: string, names: string, ns = c15) {
    for (const host of hosts.split(' ')) for (const name of names.split(' '))
        fields.set([host,ns,name].join('|'),uri);
}
const label = '{CE6537A1-D6FC-4F65-9D91-7224C49458BB}';
const filter = '{02D57815-91ED-43CB-92C2-25804820EDAC}';
bind(label,'dLbl dLbls','dlblFieldTable showDataLabelsRange spPr layout');
bind(label,'dLbl','xForSave');
bind(label,'dLbls','showLeaderLines leaderLines tx');
bind(filter,'ser','datalabelsRange');
bind(filter,'numRef strRef multiLvlStrRef','fullRef levelRef formulaRef');
bind('{6F2FDCE9-48DA-4B69-8628-5D25D57E5C99}','ser','invertSolidFillFmt',c14);

bind('{781A3756-C4B2-4CAC-9D66-4F8BD8637D16}','chartSpace','pivotOptions',c14);
bind('{E28EC0CA-F0BB-4C9C-879D-F8772B89E7AC}','chartSpace','pivotOptions16',c16);
bind('{723BEF56-08C2-4564-9609-F4CBC75E7E54}','chartSpace','pivotSource');
bind('{F40574EE-89B7-4290-83BB-5DA773EAF853}','catAx dateAx serAx valAx','numFmt');
bind('{E218EAE0-A670-482B-9A64-EF95B99D9540}','strLit','autoCat');

const children=(node: Element): Element[] => node.children.filter((child):child is Element=>child.kind==='element');
const child=(node: Element, key: string)=>children(node).find(item=>item.name.namespaceUri===node.name.namespaceUri && item.name.localName===key);
type Slot={key:string; host:string; name:string; signature:string; value?:string; fallback?:number};
type Entry={slot:Slot; parent:Element; list:Element; ext:Element; fallback?:Element} | {slot:Slot;remove:()=>void;restore?:(get:ValueLookup)=>void};

// MS-ODRAWXML §2.7.3.5 and §3.1.1. Only allow removing a simple,
// self-contained pair. Retain the legacy style at the same position.
function chartStyle(root:Element):Entry|undefined {
    if (child(root,'style')) return;
    const alternatives=children(root).filter(e=>e.name.namespaceUri===mc && e.name.localName==='AlternateContent');
    if (alternatives.length!==1) return;
    const list=itemAt(alternatives, 0);
    const [choice,old,...rest]=children(list);
    if (!choice || !old || rest.length || choice.name.namespaceUri!==mc || old.name.namespaceUri!==mc ||
        choice.name.localName!=='Choice' || old.name.localName!=='Fallback') return;
    const requirement=getOoxmlAttribute(choice,'','Requires')?.trim();
    const ns=[choice,list,root].map(n=>n.attributes.find(a=>a.name.namespaceUri===OOXML_NAMESPACE.xmlns &&
        a.name.localName===requirement)?.value).find(v=>v!==undefined);
    if (ns!==c14 || children(choice).length!==1 || children(old).length!==1) return;
    if ([choice,old,list].some(n=>n.attributes.some(a=>a.name.namespaceUri!==OOXML_NAMESPACE.xmlns &&
        !(n===choice && !a.name.namespaceUri && a.name.localName==='Requires')))) return;
    const ext=itemAt(children(choice), 0), fallback=itemAt(children(old), 0);
    if ([ext,fallback].some(n=>n.attributes.some(a=>a.name.namespaceUri!==OOXML_NAMESPACE.xmlns &&
        (a.name.namespaceUri || a.name.localName!=='val')))) return;
    if (ext.name.namespaceUri!==c14 || fallback.name.namespaceUri!==root.name.namespaceUri ||
        ext.name.localName!=='style' || fallback.name.localName!=='style' || children(ext).length || children(fallback).length ||
        fallback.name.prefix!==root.name.prefix) return;
    const value=getOoxmlAttribute(ext,'','val'), original=getOoxmlAttribute(fallback,'','val');
    if (!/^[0-9]+$/u.test(value??'') || !/^[0-9]+$/u.test(original??'') ||
        Number(original)<1 || Number(original)>48 || Number(value)!==Number(original)+100) return;
    const signature=sha256Hex(Buffer.from(JSON.stringify(list)));
    return {slot:{key:'chartSpace/style',host:'chartSpace',name:'style',...optionalField('value', value),fallback:Number(original),signature},
        parent:root,list,ext,fallback};
}

function extensionValue(node:Element,chartNamespace:string):string|undefined {
    const key=node.name.localName;
    if (key==='autoCat') return getOoxmlAttribute(node,'','val')??'1';
    if (key==='numFmt') return getOoxmlAttribute(node,'','formatCode')?.slice(0,256);
    if (key==='pivotSource') {
        const source=children(node).find(t=>t.name.namespaceUri===chartNamespace && t.name.localName==='name');
        return source?.children.map(n=>n.kind==='text'?n.value:'').join('').slice(0,256);
    }
    if (key==='pivotOptions' || key==='pivotOptions16') return children(node)
        .filter(n=>n.name.namespaceUri===node.name.namespaceUri)
        .map(n=>n.name.localName+'='+String(getOoxmlAttribute(n,'','val')??'0')).join(',').slice(0,256);
    return undefined;
}

function hasCategoryFilter(series:Element):boolean {
    const list=child(series,'extLst');
    if (!list) return false;
    return children(list).some(ext=>ext.name.namespaceUri===series.name.namespaceUri &&
        ext.name.localName==='ext' && getOoxmlAttribute(ext,'','uri')?.toUpperCase()===filter &&
        children(ext).some(item=>item.name.namespaceUri===c15 && item.name.localName==='categoryFilterExceptions' &&
            child(item,'categoryFilterException')));
}

function collect(root: Element) {
    const ns = root.name.namespaceUri;
    const matches: Entry[]=[];
    if (root.name.localName!=='chartSpace' || ns!==OOXML_NAMESPACE.chart && ns!==OOXML_NAMESPACE.strictChart) return matches;
    const style=chartStyle(root);
    if(style) matches.push(style);
    function walk(node: Element, key: string, plot?: string, filtered=false) {
        const host=node.name.localName;
        if (host.endsWith('Chart')) plot=host;
        if (host==='ser') filtered=hasCategoryFilter(node);
        if (host==='extLst') return;
        if (host==='ser') matches.push(...pointExtensions(node,key,ns));
        if (host==='cat') matches.push(...categorySlot(node,key));
        if (host==='chart') matches.push(...chartDisplayOption(node,key));
        if (['numFmt','numCache','numLit'].includes(host))matches.push(...formatExtensions(node,key));
        const list=child(node,'extLst');
        if (list) for (const ext of children(list)) {
            if (ext.name.namespaceUri!==ns || ext.name.localName!=='ext') continue;
            const payload=children(ext),data=payload[0];
            if (payload.length!==1 || !data) continue;
            const name=data.name.localName;
            const uri=fields.get([host,data.name.namespaceUri,name].join('|'));
            if (!uri || getOoxmlAttribute(ext,'','uri')?.toUpperCase()!==uri) continue;
            if (name==='invertSolidFillFmt' && !['barChart','bar3DChart','bubbleChart'].includes(plot??'')) continue;
            if (name==='autoCat' && (!filtered || !key.includes('/cat['))) continue;
            const signature=sha256Hex(Buffer.from(JSON.stringify(data)));
            const value=extensionValue(data,ns);
            matches.push({slot:{key:key+'/'+name,name,host,signature,...(value!==undefined?{value}:{})},parent:node,list,ext});
        }
        // Keep the walk bounded to known chart containers. Never descend
        // into cached points, fills, foreign extensions or inactive choices.
        const counts=new Map<string,number>();
        for (const item of children(node)) {
            if (item.name.namespaceUri!==ns) continue;
            const tag=item.name.localName;
            if (!tag.endsWith('Chart') && !tag.endsWith('Ax') && ![
                'chart','plotArea','ser','dLbls','dLbl','cat','val','tx','xVal','yVal',
                'bubbleSize','numRef','strRef','multiLvlStrRef','strLit','numFmt','numCache','numLit',
            ].includes(tag)) continue;
            const seq=counts.get(tag)??0;
            counts.set(tag,seq+1);
            const idx=child(item,tag.endsWith('Ax')?'axId':'idx');
            const id=getOoxmlAttribute(idx,'','val');
            if (typeof id==='string' && !/^-?[0-9]+$/u.test(id)) continue;
            walk(item,key+'/'+tag+(id!==undefined?'#'+id:'['+seq+']'),plot,filtered);
        }
    }
    walk(root,'chartSpace');
    // numFmt is only defined alongside a non-worksheet pivot source.
    return matches.some(entry=>entry.slot.name==='pivotSource') ? matches :
        matches.filter(entry=>entry.slot.name!=='numFmt');
}
export function officeChartExtensions(root: Element) {
    return collect(root).map(entry=>entry.slot);
}

function selectedExtension(root:Element, target:Pick<Slot,'key'|'signature'>) {
    const matches=collect(root).filter(entry=>entry.slot.key===target?.key);
    const item=matches[0];
    if (matches.length!==1 || !item || target.signature!==item.slot.signature)
        throw new Error('Missing, stale or ambiguous DOCX chart extension');
    return item;
}
export function restoreChartPoint(root:Element, target:Pick<Slot,'key'|'signature'>, get:ValueLookup){
    const item=selectedExtension(root,target);
    if (!('restore' in item) || !item.restore) throw new Error('Select a filtered chart point');
    item.restore(get);
    item.remove();
}
export function removeOfficeChartExtension(root:Element, target:Pick<Slot,'key'|'signature'>) {
    const item=selectedExtension(root,target);
    if ('remove' in item) return item.remove();
    const {list,ext,parent}=item;
    if (item.fallback) {
        parent.children.splice(parent.children.indexOf(list),1,item.fallback);
        return;
    }
    if (item.slot.name==='pivotSource' && collect(root).some(entry=>entry.slot.name==='numFmt'))
        throw new Error('Remove dependent axis number formats before removing the DOCX pivot source');
    list.children.splice(list.children.indexOf(ext),1);
    if (!children(list).length) parent.children.splice(parent.children.indexOf(list),1);
}
