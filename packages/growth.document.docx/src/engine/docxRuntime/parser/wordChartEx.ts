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
import { getOoxmlAttribute, OOXML_NAMESPACE, parseOoxmlXml } from '@mokrew/document/opc/ooxml/index';
import { parseRelationships } from '@mokrew/document/opc/projection/xml';
import type { NativeElement as Node } from '../ast/wordNodes.js';
import { internalDocxTarget } from '../opc/internalTarget.js';
import { wordChartReferenceIssue, chartExNamespace as cx } from '../wordChartDrawing.js';

type Source = Parameters<typeof parseRelationships>[0];
const elements=(node?:Pick<Node,'children'>)=>node?.children.filter((item):item is Node=>item.kind==='element')??[];
const children=(node:Pick<Node,'children'>|undefined,name:string)=>elements(node).filter(n=>n.name.namespaceUri===cx && n.name.localName===name);
const child=(node:Pick<Node,'children'>|undefined,name:string)=>{
    const all=children(node,name);
    return all.length===1 ? all[0] : undefined;
};
const attr=(node:Node|undefined,key:string):string|undefined=>getOoxmlAttribute(node,'',key);
const uint=(v:string|undefined)=>v!==undefined && /^[0-9]+$/u.test(v) && Number(v)<=0xffffffff;

export function chartExRoot(pkg:Source, target:string|undefined) {
    if (!target || !pkg.hasPart(target)
        || pkg.partTypes && pkg.partTypes.get(target)!=='application/vnd.ms-office.chartex+xml') return;
    try {
        const part=pkg.readXmlPart?.(target);
        const xml=part && 'tree' in part ? part.tree : part ?? parseOoxmlXml(pkg.readText(target) ?? '',target);
        const root=child(xml,'chartSpace');
        if (root && child(root,'chartData') && child(root,'chart')) return root;
    } catch {
        // Optional ChartEx payloads may have an authored image or chart fallback.
    }
    return undefined;
}

// A plain array of clustered columns is drawable from the saved local
// values. A histogram, stacked map, linked range or richer series must keep
// the application's fallback instead of inventing a column approximation.
export function chartExCanDraw(root:Node) {
    const chart=child(root,'chart'),area=child(chart,'plotArea');
    const region=child(area,'plotAreaRegion'),series=children(region,'series');
    const dataPart=child(root,'chartData'),sources=children(dataPart,'data');
    if (children(dataPart,'externalData').length
        || elements(area).some(n=>n.name.namespaceUri!==cx || n.name.localName!=='plotAreaRegion')
        || elements(region).some(n=>n.name.namespaceUri!==cx || n.name.localName!=='series')) return false;
    if (!series.length || !sources.length) return false;
    return series.every(item=>{
        const id=attr(child(item,'dataId'),'val');
        if (attr(item,'layoutId')!=='clusteredColumn' || !uint(id)
            || !['0','false'].includes(attr(item,'hidden')??'0') || attr(item,'ownerIdx')!==undefined
            || elements(item).some(n=>n.name.namespaceUri!==cx || !['tx','dataId'].includes(n.name.localName))) return false;
        const matching=sources.filter(s=>uint(attr(s,'id')) && Number(attr(s,'id'))===Number(id));
        if (matching.length!==1 || attr(matching[0],'id')!==id) return false;
        const data=matching[0];
        const values=child(data,'numDim'),cats=child(data,'strDim');
        if (!values || attr(values,'type')!=='val' || children(data,'strDim').length>1 || cats && attr(cats,'type')!=='cat') return false;
        return [values,...(cats?[cats]:[])].every(dim=>{
            const level=child(dim,'lvl'),count=attr(level,'ptCount');
            if (children(dim,'f').length || !level || !uint(count) || Number(count)>100000 || !children(level,'pt').length) return false;
            const used=new Set<number>();
            return children(level,'pt').every(pt=>{
                const index=attr(pt,'idx');
                if (!uint(index) || Number(index)>=Number(count) || used.has(Number(index))) return false;
                used.add(Number(index));
                if (dim===values) {
                    const text=pt.children.map(n=>n.kind==='text'?n.value:'').join('').trim();
                    if (!text || !Number.isFinite(Number(text))) return false;
                }
                return true;
            });
        });
    });
}

export function chartExChoiceSupport(pkg:Source, partPath:string) {
    let relations:ReturnType<typeof parseRelationships>|undefined;
    return (choice:Node, requires:{namespace:string|undefined}[])=>{
        if (!requires.some(entry=>entry.namespace===cx)) return true;
        relations??=parseRelationships(pkg,partPath);
        let count=0;
        function visit(node:Node,placement?:Node):boolean {
            const {namespaceUri:ns,localName:name}=node.name;
            if (name==='inline'||name==='anchor') placement=node;
            if (ns===cx) {
                if (name!=='chart' || !placement) return false;
                const rel=placement.name.namespaceUri===OOXML_NAMESPACE.strictWordprocessingDrawing
                    ? OOXML_NAMESPACE.strictRelationshipAttributes:OOXML_NAMESPACE.relationshipAttributes;
                const relation=relations?.get(getOoxmlAttribute(node,rel,'id') ?? '');
                if (!relation || wordChartReferenceIssue(placement,node,relation.type)) return false;
                const root=chartExRoot(pkg,internalDocxTarget(relation));
                if (!root || !chartExCanDraw(root)) return false;
                count++;
                return true;
            }
            return elements(node).every(n=>visit(n,placement));
        }
        return visit(choice) && count>0;
    };
}
