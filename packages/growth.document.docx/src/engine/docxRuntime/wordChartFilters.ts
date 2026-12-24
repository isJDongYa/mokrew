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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { childOoxmlElements, getOoxmlAttribute, ooxmlName, OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/index';

type Node = OoxmlXmlElement;
const extension = 'http://schemas.microsoft.com/office/drawing/2012/chart';
const filterUri = '{02D57815-91ED-43CB-92C2-25804820EDAC}';
const filtered = new Map<string,string>([
    ['areaChart', 'Area'], ['area3DChart', 'Area'], ['barChart', 'Bar'], ['bar3DChart', 'Bar'],
    ['bubbleChart', 'Bubble'], ['lineChart', 'Line'], ['line3DChart', 'Line'], ['pieChart', 'Pie'],
    ['pie3DChart', 'Pie'], ['radarChart', 'Radar'], ['scatterChart', 'Scatter'],
    ['surfaceChart', 'Surface'], ['surface3DChart', 'Surface'],
]);
const chartChildren = (parent: Node, ns: string, name: string): Node[] =>
    parent ? childOoxmlElements(parent, ns, name) : [];

function fields(parent: Node, field: string, tag: string) {
    const ns = parent.name.namespaceUri;
    return chartChildren(parent,ns,'extLst').flatMap(list => chartChildren(list,ns,'ext').flatMap(ext => {
        if (getOoxmlAttribute(ext,'','uri')?.toUpperCase() !== filterUri) return [];
        return chartChildren(ext,extension,field).flatMap(wrapper =>
            chartChildren(wrapper,extension,tag).map(node => ({list,ext,wrapper,node})));
    }));
}

// MS-ODRAWXML 2.6: only the wrapper and its first child are in c15.
// The nested series data is classic ChartML. Never scan descendants for
// 'ser': that would combine the filtered cache with ordinary visible data.
export function filteredChartSeries(plot: Node) {
    const family = filtered.get(plot.name.localName);
    return family ? fields(plot,'filtered'+family+'Series','ser') : [];
}

export function filteredChartCaptions(series: Node) {
    return {title:fields(series,'filteredSeriesTitle','tx'),categories:fields(series,'filteredCategoryTitle','cat')};
}

export function chartFilterReferences(source: Node) {
    if (!source) return;
    const ns = source.name.namespaceUri;
    for (const kind of ['numRef','strRef','multiLvlStrRef']) {
        const ref = chartChildren(source,ns,kind)[0];
        if (!ref) continue;
        const result: Record<string,string> = {};
        for (const field of ['fullRef','levelRef','formulaRef']) {
            const values = fields(ref,field,'sqref');
            const text = values[0]?.node.children?.find(child => child.kind === 'text')?.value;
            if (values.length === 1 && text) result[field] = text;
        }
        if (Object.keys(result).length) return result;
    }
    return undefined;
}

function position(ser: Node, ns: string, key: string) {
    const fields = chartChildren(ser,ns,key);
    const value = getOoxmlAttribute(fields[0],'','val');
    if (fields.length !== 1 || !/^[0-9]+$/u.test(value ?? '') || Number(value)>0xffffffff)
        throw new Error('Invalid DOCX chart series '+key);
    return Number(value);
}
const remove = (parent: Node, node: Node) => {
    const at = parent.children.indexOf(node);
    if (at < 0) throw new Error('Missing DOCX filtered chart series');
    parent.children.splice(at,1);
};
const elements = (parent: Node): Node[] => childOoxmlElements(parent, undefined, undefined);
function promote(parent: Node, field: ReturnType<typeof fields>[number], name: string, offset: number) {
    const {list,ext,wrapper,node} = field;
    if (elements(wrapper).length !== 1 || elements(ext).length !== 1) throw new Error('Ambiguous DOCX chart filter extension');
    // Carry namespace declarations in scope on the extension to the promoted
    // subtree. Keep declarations nearest the series when a prefix is shadowed.
    for (const from of [wrapper,ext,list]) {
        for (const a of from.attributes) {
            if (a.name.namespaceUri !== 'http://www.w3.org/2000/xmlns/') continue;
            if (a.name.localName === parent.name.prefix && a.value !== parent.name.namespaceUri)
                throw new Error('Conflicting DOCX chart namespace in filter');
            if (!node.attributes.some(b=>b.name.qualifiedName===a.name.qualifiedName)) node.attributes.push(a);
        }
    }
    node.name = ooxmlName(parent.name.prefix,name,parent.name.namespaceUri);
    parent.children.splice(offset,0,node);
    remove(list,ext);
    if (!elements(list).length) remove(parent,list);
}

export function restoreChartFilter(chart: Node, query: {plotIndex:number;index:number;kind:'series'|'categories'|'title'}) {
    const ns = chart.name.namespaceUri;
    if (!([OOXML_NAMESPACE.chart,OOXML_NAMESPACE.strictChart]).some(uri => uri === ns)
        || !query || !['series','categories','title'].includes(query.kind)
        || !Number.isSafeInteger(query.index) || query.index < 0 || !Number.isSafeInteger(query.plotIndex) || query.plotIndex < 0)
        throw new TypeError('Invalid DOCX chart filter selection');
    const area = chartChildren(chart,ns,'plotArea')[0];
    const plot = area && elements(area).filter(item=>item.name.namespaceUri===ns &&
        (filtered.has(item.name.localName) || ['doughnutChart','ofPieChart','stockChart'].includes(item.name.localName)))[query.plotIndex];
    if (!plot) throw new Error('Missing DOCX chart plot for filter');
    const visible = chartChildren(plot,ns,'ser');
    const selected = visible.filter(ser=>position(ser,ns,'idx')===query.index);
    if (query.kind==='series') {
        const matches = filteredChartSeries(plot).filter(item=>position(item.node,ns,'idx')===query.index);
        if (selected.length || matches.length!==1) throw new Error('Missing or ambiguous DOCX filtered series');
        const match = itemAt(matches, 0);
        const order = position(match.node,ns,'order');
        const orders=visible.map(ser=>position(ser,ns,'order'));
        if (orders.some((v,i)=>v===order || i>0 && v<=itemAt(orders, i-1))) throw new Error('Ambiguous DOCX chart series order');
        const next = visible.find(ser=>position(ser,ns,'order')>order);
        const last = visible.at(-1) ?? elements(plot).filter(item=>item.name.namespaceUri===ns &&
            ['grouping','varyColors','barDir','scatterStyle','radarStyle'].includes(item.name.localName)).at(-1);
        promote(plot,match,'ser',next?plot.children.indexOf(next):last?plot.children.indexOf(last)+1:0);
        return;
    }
    const series = selected[0];
    if (selected.length!==1 || !series) throw new Error('Missing or ambiguous DOCX chart series');
    const matches = filteredChartCaptions(series)[query.kind];
    const key = query.kind==='categories'?'cat':'tx';
    if (matches.length!==1 || chartChildren(series,ns,key).length) throw new Error('Missing or ambiguous DOCX filtered chart caption');
    if (key==='cat' && ['scatterChart','bubbleChart'].includes(plot.name.localName))
        throw new Error('DOCX scatter and bubble charts have no category data');
    const next = elements(series).find(item=>item.name.namespaceUri===ns && (key==='tx'
        ? !['idx','order'].includes(item.name.localName) : ['val','shape','smooth','extLst'].includes(item.name.localName)));
    promote(series,itemAt(matches, 0),key,next?series.children.indexOf(next):series.children.length);
}
