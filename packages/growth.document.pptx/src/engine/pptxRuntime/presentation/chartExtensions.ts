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
import { omitUndefined, optionalField } from '@mokrew/contracts/field-values';
import type { ChartField } from '../ast/chartFields.js';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { pptxChartSeriesNodes } from './chartSeriesFilter.js';

// Read only extensions of an identified chart owner. In particular a matching
// local name inside a drawing, fallback preview or unrelated ext is not a point.
type Node = import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement;
type Match = { field: ChartField; node: Node; parent: Node; ancestors: Node[] };
const c = OOXML_NAMESPACE.chart;
const office = 'http://schemas.microsoft.com/office/drawing/';
const ns = { c14: office+'2007/8/2/chart', c15: office+'2012/chart', c16: office+'2014/chart',
  c16ac: office+'2014/chart/ac', c16r3: office+'2017/03/chart', format: office+'2015/06/chart' };
const filterUri = '{02D57815-91ED-43CB-92C2-25804820EDAC}';
const nodes = (parent:Node|undefined, name?:string, uri:string=c):Node[] =>
  parent ? childOoxmlElements(parent,uri,name) : [];
const child = (parent:Node|undefined, name:string, uri:string=c) => nodes(parent,name,uri)[0];
const attr = (node:Node|undefined, key='val'):string|undefined => getOoxmlAttribute(node,'',key);
const text = (node:Node|undefined) => node?.children.map(x=>'value' in x ? x.value : '').join('');
const boolFlags = (node:Node,keys:string[]) => Object.freeze(Object.fromEntries(keys.flatMap(name=>{
  const flag = child(node,name,node.name.namespaceUri);
  return flag ? [[name, ['true','1'].includes(attr(flag) ?? 'false')]] : [];
})));
function levels(source:Node|undefined) {
  if (!source) return undefined;
  const levels = nodes(source,'lvl');
  return Object.freeze((levels.length ? levels : [source]).map(level=>Object.freeze(nodes(level,'pt')
    .map(point=>Object.freeze({index:Number(attr(point,'idx')),value:text(child(point,'v')) ?? ''})))));
}

export function scanChartExtensions(space:Node):Match[] {
  const area = child(child(space,'chart'),'plotArea');
  const matches:Match[] = [];
  function visit(host:Node,scope:{seriesIndex?:number;axisId?:string}) {
    const owner = host.name.localName;
    const lists = nodes(host,'extLst');
    const add = (version:string,node:Node,parent:Node,ancestors:Node[],details: Partial<ChartField>={})=>{
      const name = details.name ?? node.name.localName;
      const id = [version,name,owner,scope.seriesIndex,scope.axisId,details.pointId].filter(x=>x!==undefined).join(':');
      const field = Object.freeze({id,version,name,host:owner,...scope,...details});
      matches.push({field,node,parent,ancestors});
      return id;
    };
    // The locale-qualified attribute is distinct from both the ordinary
    // formatCode attribute and an identically named extension element.
    const code: string|undefined = getOoxmlAttribute(host,ns.format,'formatcode2');
    if (code!==undefined && owner==='numFmt') add('format',host,host,[],{name:'@formatcode2',value:code});
    for (const list of lists) for(const ext of nodes(list,'ext')) {
      const uri = attr(ext,'uri')?.toUpperCase();
      const read = (v:keyof typeof ns,name:string,required?:string) =>
        !required || required===uri ? nodes(ext,name,ns[v]) : [];
      const ancestors = [list,host];
      if (owner==='chartSpace') {
        for (const pivot of read('c14','pivotOptions','{781A3756-C4B2-4CAC-9D66-4F8BD8637D16}'))
          add('c14',pivot,ext,ancestors,{flags:boolFlags(pivot,['dropZoneFilter','dropZoneCategories','dropZoneData','dropZoneSeries','dropZonesVisible'])});
        for (const source of read('c15','pivotSource','{723BEF56-08C2-4564-9609-F4CBC75E7E54}'))
          add('c15',source,ext,ancestors,{...optionalField('value', attr(child(source,'fmtId'))),...optionalField('reference', text(child(source,'name')))});
        for (const pivot of read('c16','pivotOptions16','{E28EC0CA-F0BB-4C9C-879D-F8772B89E7AC}'))
          add('c16',pivot,ext,ancestors,{flags:boolFlags(pivot,['showExpandCollapseFieldButtons'])});
      }
      if (owner==='chart') for (const display of read('c16r3','dataDisplayOptions16'))
        add('c16r3',display,ext,ancestors,{flags:boolFlags(display,['dispNaAsBlank'])});
      if (scope.axisId!==undefined && owner.endsWith('Ax')) {
        for (const fmt of read('c15','numFmt','{F40574EE-89B7-4290-83BB-5DA773EAF853}'))
          add('c15',fmt,ext,ancestors,{...optionalField('value', attr(fmt,'formatCode'))});
      }
      if (owner==='numCache' || owner==='numLit' || owner==='dLbl' || owner.endsWith('Ax'))
        for (const fmt of read('format','formatcode2')) add('format',fmt,ext,ancestors,{...optionalField('value', text(fmt))});
      if (owner==='strLit') for(const auto of read('c15','autoCat','{E218EAE0-A670-482B-9A64-EF95B99D9540}'))
        add('c15',auto,ext,ancestors,{value:attr(auto)??'true'});
      if (owner!=='ser') continue;
      for (const [label,key] of [['filteredSeriesTitle','tx'],['filteredCategoryTitle','cat']] as const) {
        for (const item of read('c15',label,filterUri)) {
          const title = child(item,key,ns.c15);
          const source = nodes(title)[0];
          const cache = nodes(source).find(x=>x.name.localName.endsWith('Cache')) ?? source;
          add('c15',item,ext,ancestors,omitUndefined({reference: text(child(source,'f')),value: text(child(title,'v')),levels: levels(cache)}));
        }
      }
      for (const literal of read('c16ac','multiLvlStrLit')) add('c16ac',literal,ext,ancestors,{...optionalField('levels', levels(literal))});
      for (const map of read('c16','datapointuniqueidmap')) {
        const parentId = add('c16',map,ext,ancestors);
        for (const entry of nodes(map,'ptentry',ns.c16)) {
          const pointId=attr(child(entry,'uniqueID',ns.c16));
          const pointIndex=Number(text(child(entry,'ptidx',ns.c16)));
          if (pointId && Number.isInteger(pointIndex) && pointIndex>=0 && pointIndex<=0xffffffff)
            add('c16',entry,map,[ext,...ancestors],{parentId,pointId,pointIndex});
        }
      }
      for (const version of ['c15','c16'] as const) for(const listNode of read(version,'categoryFilterExceptions',version==='c15'?filterUri:undefined)) {
        const parentId=add(version,listNode,ext,ancestors);
        for(const exception of nodes(listNode,'categoryFilterException',ns[version])) {
          const pointId=version==='c15' ? text(child(exception,'sqref',ns.c15)) : attr(child(exception,'uniqueId',ns.c16));
          if (!pointId) continue;
          const id=add(version,exception,listNode,[ext,...ancestors],{parentId,pointId});
          for(const prop of nodes(exception,undefined,ns[version])) {
            const name=prop.name.localName;
            if (!['bubble3D','invertIfNegative','explosion','spPr','marker','dLbl'].includes(name)) continue;
            const value = name==='marker' ? attr(child(prop,'symbol')) : name==='spPr'
              ? attr(nodes(child(prop,'solidFill',OOXML_NAMESPACE.drawingml),undefined,OOXML_NAMESPACE.drawingml)[0])
              : name==='dLbl' ? attr(child(prop,'idx')) : attr(prop);
            add(version,prop,exception,[listNode,ext,...ancestors],{parentId:id,pointId,...optionalField('value', value)});
          }
        }
      }
    }
  }
  visit(space,{});
  const chart=child(space,'chart');
  if (chart) visit(chart,{});
  for (const item of nodes(area)) {
    if (item.name.localName.endsWith('Ax')) {
      const axisId = attr(child(item,'axId'));
      if (axisId===undefined) continue;
      visit(item,{axisId});
      for(const fmt of nodes(item,'numFmt')) visit(fmt,{axisId});
    }
    if (!item.name.localName.endsWith('Chart')) continue;
    for (const series of pptxChartSeriesNodes(item)) {
      const seriesIndex=Number(attr(child(series,'idx')));
      if (!Number.isSafeInteger(seriesIndex)) continue;
      visit(series,{seriesIndex});
      for(const cat of nodes(series,'cat')) for(const literal of nodes(cat,'strLit')) visit(literal,{seriesIndex});
      for(const val of nodes(series,'val')) {
        for(const literal of [...nodes(val,'numLit'),...nodes(child(val,'numRef'),'numCache')]) visit(literal,{seriesIndex});
      }
    }
  }
  return matches;
}
