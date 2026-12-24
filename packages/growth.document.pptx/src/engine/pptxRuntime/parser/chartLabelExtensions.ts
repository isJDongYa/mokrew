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
import { compactPptxFields } from '../ast/dictionary.js';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import type { PptxChartLabelExtensions, PptxChartLabels } from '../ast/chartSources.js';

type Node = import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement;
const c = OOXML_NAMESPACE.chart;
const a = OOXML_NAMESPACE.drawingml;
const c14 = 'http://schemas.microsoft.com/office/drawing/2007/8/2/chart';
const c15 = 'http://schemas.microsoft.com/office/drawing/2012/chart';
const labelsUri = '{CE6537A1-D6FC-4F65-9D91-7224C49458BB}';
const filtersUri = '{02D57815-91ED-43CB-92C2-25804820EDAC}';
const autoUri = '{E218EAE0-A670-482B-9A64-EF95B99D9540}';
const inverseUri = '{6F2FDCE9-48DA-4B69-8628-5D25D57E5C99}';
const nodes = (node: Node | undefined, ns: string, name?: string): Node[] => node ? childOoxmlElements(node,ns,name) : [];
const child = (node: Node | undefined, ns: string, name: string) => nodes(node,ns,name)[0];
const attr = (el: Node | undefined, key = 'val'): string | undefined => getOoxmlAttribute(el,'',key);
const text = (el: Node | undefined) => el?.children.map(x => 'value' in x ? x.value : '').join('');
const bool = (el: Node | undefined) => {
  if (!el) return undefined;
  const value = attr(el) ?? 'true';
  return ['1','true'].includes(value) ? true : ['0','false'].includes(value) ? false : undefined;
};
const compact = <T extends Record<string, unknown>>(fields: T) => {
  const values = compactPptxFields(fields);
  return Object.keys(values).length ? Object.freeze(values) : undefined;
};

function extensions(owner: Node | undefined, uri: string, ns: string = c15) {
  const result = new Map<string,Node>();
  for (const ext of nodes(child(owner,c,'extLst'),c,'ext')) {
    if (attr(ext,'uri')?.toUpperCase() !== uri) continue;
    for (const node of nodes(ext,ns)) {
      if (!result.has(node.name.localName)) result.set(node.name.localName,node);
    }
  }
  return result;
}

export function readChartSourceExtensions(source: Node) {
  if (source.name.namespaceUri !== c) return {};
  if (source.name.localName === 'strLit') {
    const autoCat = bool(extensions(source,autoUri).get('autoCat'));
    return autoCat === undefined ? {} : {autoCat};
  }
  if (!['numRef','strRef','multiLvlStrRef'].includes(source.name.localName)) return {};
  const parts = extensions(source,filtersUri);
  const ref = (key:string) => text(child(parts.get(key),c15,'sqref'));
  const references = compact({formula:ref('formulaRef'), full:ref('fullRef'), level:ref('levelRef')});
  return references ? {references} : {};
}

function formulaRecord(parent:Node|undefined, local:string) {
  const formula = text(child(parent,c15,'f'));
  if (!formula) return undefined;
  const cache = child(parent,c15,local);
  const points = cache && nodes(cache,c,'pt').flatMap(point => {
    const raw = attr(point,'idx');
    if (!raw || !/^\d+$/u.test(raw) || Number(raw) > 4294967295) return [];
    return [Object.freeze({index:Number(raw),value:text(child(point,c,'v')) ?? ''})];
  });
  return Object.freeze({ formula, ...(points ? {points:Object.freeze(points.sort((x,y)=>x.index-y.index))} : {}) });
}

function labelData(owner:Node|undefined, single:boolean):PptxChartLabels | undefined {
  const parts = extensions(owner,labelsUri);
  if (!parts.size) return undefined;
  const fields = nodes(parts.get('dlblFieldTable'),c15,'dlblFTEntry').flatMap(entry => {
    const id = text(child(entry,c15,'txfldGUID'));
    const values = formulaRecord(entry,'dlblFieldTableCache');
    return id && values ? [Object.freeze({id,...values})] : [];
  });
  const manual = child(parts.get('layout'),c,'manualLayout');
  const value = (local:string) => attr(child(manual,c,local));
  const geometry = attr(child(parts.get('spPr'),a,'prstGeom'),'prst');
  const line = !single ? child(child(parts.get('leaderLines'),c,'spPr'),a,'ln') : undefined;
  const rich = !single ? child(parts.get('tx'),c,'rich') : undefined;
  const paragraphs = nodes(rich,a,'p').map(p => nodes(p,a).map(run => text(child(run,a,'t')) || '').join(''));
  return compact({
    fields:fields.length ? Object.freeze(fields) : undefined,
    forSave:single ? bool(parts.get('xForSave')) : undefined,
    showRange:bool(parts.get('showDataLabelsRange')), geometry,
    layout:manual && compact({x:single ? undefined : value('x'),y:single ? undefined : value('y'),width:value('w'),height:value('h')}),
    showLeaderLines:!single ? bool(parts.get('showLeaderLines')) : undefined,
    leaderLineWidth:attr(line,'w'), text:rich ? paragraphs.join('\n') : undefined,
  });
}

export function readPptxSeriesLabels(series: Node, ns: string): PptxChartLabelExtensions | undefined {
  if (ns !== c) return undefined;
  const range = formulaRecord(extensions(series,filtersUri).get('datalabelsRange'),'dlblRangeCache');
  const labels = child(series,c,'dLbls');
  const points = nodes(labels,c,'dLbl').flatMap(item => {
    const data = labelData(item,true);
    const id = attr(child(item,c,'idx'));
    return data && id && /^\d+$/u.test(id) && Number(id) <= 4294967295 ? [Object.freeze({...data,index:Number(id)})] : [];
  });
  return compact({ range, group:labelData(labels,false), points:points.length ? Object.freeze(points) : undefined });
}

export function readPptxNegativeFill(series: Node, plot: Node): Node | undefined {
  if (plot.name.namespaceUri !== c || !['barChart','bar3DChart','bubbleChart'].includes(plot.name.localName)
    || child(series,c,'invertIfNegative')) return undefined;
  const shape = child(series,c,'spPr');
  if (shape && !child(shape,a,'solidFill')) return undefined;
  const inverse = extensions(series,inverseUri,c14).get('invertSolidFillFmt');
  return nodes(child(child(inverse,c14,'spPr'),a,'solidFill'),a)[0];
}
