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
import type { OoxmlXmlAttribute, OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { setOoxmlAttribute, cloneOoxmlNode, ooxmlElement, ooxmlName, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import type { PptxChartSourceEdit } from '../ast/chartSources.js';
import { chartCacheElement, isolatedChart, replaceChartCache } from '../presentation/editorChart.js';
import { CATEGORY_VALUE_CHARTS } from '../presentation/editorConstants.js';
import { attribute, elementChildren, firstChild, firstChildInNamespace, elementChildrenInNamespace, setElementText } from '../presentation/editorXmlSupport.js';
import { pptxSeriesCategories } from '../presentation/chartTypes.js';
import { pptxChartSeriesNodes } from '../presentation/chartSeriesFilter.js';

export function writePptxChartSeries(entries: Map<string, Uint8Array>, edit: PptxChartSourceEdit): void {
  const { part, document, plotArea } = isolatedChart(entries, edit);
  const plots = elementChildren(plotArea).filter(({ name }) => /Chart$/u.test(name.localName));
  const [plot] = plots;
  if (!plot || plots.length !== 1 || !CATEGORY_VALUE_CHARTS.has(plot.name.localName)) {
    throw new Error('PPTX chart source edit requires one category/value plot');
  }
  if (edit.kind === 'chartSeriesOrder') arrangeSeries(plot,edit);
  else if (edit.kind === 'insertChartSeries') insertSeries(plot, edit);
  else {
    const series = pptxChartSeriesNodes(plot).find((node, position) =>
      Number(attribute(firstChild(node, 'idx'), 'val') ?? position) === edit.seriesIndex);
    if (!series) throw new Error(`PPTX chart series was not found: ${edit.seriesIndex}`);
    const source = firstChild(firstChild(series, 'val'), 'numRef');
    const formula = firstChild(source, 'f');
    if (!source || !formula || !firstChild(source, 'numCache')) throw new Error('PPTX chart numeric cache changed before writeback');
    setElementText(formula, edit.formula);
    if(edit.categoryFormula && edit.categories) {
      const ref=firstChild(firstChild(series,'cat'),'strRef');
      const f=firstChild(ref,'f');
      if (!ref || !f || !firstChild(ref,'strCache')) throw new Error('PPTX chart category cache changed before writeback');
      setElementText(f,edit.categoryFormula);
      replaceChartCache(ref,edit.categories,'string',ref.name.prefix,ref.name.namespaceUri);
    }
    if (edit.pointIndices) {
      const ns=source.name.namespaceUri;
      for(const [parent,name] of [[series,'dPt'],[firstChildInNamespace(series,'dLbls',ns),'dLbl']] as const) {
        if(!parent) continue;
        for(const point of elementChildrenInNamespace(parent,name,ns)) {
          const idx=firstChildInNamespace(point,'idx',ns);
          const next=edit.pointIndices[Number(attribute(idx,'val'))];
          if(!idx || next===undefined) throw new Error('Chart point index is outside the tracked range');
          if(next<0) parent.children.splice(parent.children.indexOf(point),1);
          else setOoxmlAttribute(idx,ooxmlName('','val',''),String(next));
        }
      }
    }
    if (edit.references) {
      const ns = source.name.namespaceUri;
      const c15 = 'http://schemas.microsoft.com/office/drawing/2012/chart';
      const list = firstChildInNamespace(source, 'extLst', ns);
      for (const [role, value] of Object.entries(edit.references)) {
        const scope = elementChildrenInNamespace(list,'ext',ns).filter(ext =>
          attribute(ext,'uri')?.toUpperCase() === '{02D57815-91ED-43CB-92C2-25804820EDAC}');
        const [parent] = scope.flatMap(ext => elementChildrenInNamespace(ext,role+'Ref',c15));
        const ref = firstChildInNamespace(parent,'sqref',c15);
        if (!ref) throw new Error('PPTX chart reference changed before writeback');
        setElementText(ref,value);
      }
    }
    replaceChartCache(source, edit.values as Parameters<typeof replaceChartCache>[1], 'number', source.name.prefix, source.name.namespaceUri);
  }
  writeArchiveText(entries, part, serializeOoxmlXml(document));
}

function insertSeries(plot: OoxmlXmlElement, edit: Extract<PptxChartSourceEdit, { kind: 'insertChartSeries' }>): void {
  const category = pptxSeriesCategories(plot);
  if (!category || category.categoryCount !== edit.values.length) {
    throw new Error('PPTX chart series insertion requires an unstacked plot with a shared local category range');
  }
  if (category.source.some(series => Number(attribute(firstChild(series, 'idx'), 'val')) === edit.seriesIndex
    || Number(attribute(firstChild(series, 'order'), 'val')) === edit.order)) {
    throw new Error('PPTX chart series identity already exists');
  }
  const { prefix, namespaceUri } = plot.name;
  const node = (local: string, children: OoxmlXmlNode[] = [], attrs: OoxmlXmlAttribute[] = []) => ooxmlElement(ooxmlName(prefix, local, namespaceUri), attrs, children);
  const identity = (field: string, value: number) => node(field, [], [{ name: ooxmlName('', 'val', ''), value: String(value) }]);
  const link = (owner: string, ref: string, formula: string, cache: string, values: readonly (string | number)[], type: string) => node(owner, [node(ref, [
    node('f', [{ kind: 'text', value: formula }]), chartCacheElement(cache, values, type, prefix, namespaceUri),
  ])]);
  const series = node('ser', [
    identity('idx', edit.seriesIndex), identity('order', edit.order),
    link('tx', 'strRef', edit.nameFormula, 'strCache', [edit.name], 'string'),
    cloneOoxmlNode(category.categories), link('val', 'numRef', edit.valueFormula, 'numCache', edit.values, 'number'),
  ]);
  plot.children.splice(plot.children.indexOf(itemAt(category.source, category.source.length - 1)) + 1, 0, series);
}

function arrangeSeries(plot: OoxmlXmlElement, edit:Extract<PptxChartSourceEdit,{kind:'chartSeriesOrder'}>) {
  const members=elementChildren(plot,'ser');
  const start=plot.children.indexOf(itemAt(members, 0));
  const {prefix,namespaceUri}=plot.name;
  const c=(name: string,children: OoxmlXmlNode[]=[])=>ooxmlElement(ooxmlName(prefix,name,namespaceUri),[],children);
  const reference=(owner: string,formula: string,values: readonly (string | number)[],numeric=false)=>c(owner,[c(numeric?'numRef':'strRef',[
    c('f',[{kind:'text',value:formula}]),chartCacheElement(numeric?'numCache':'strCache',values,numeric?'number':'string',prefix,namespaceUri),
  ])]);
  const replacements=edit.indices.map((index,order)=>{
    const old=members.find(item=>Number(attribute(firstChild(item,'idx'),'val'))===index);
    const current=old??c('ser',[c('idx'),c('order')]);
    if (!old && !edit.bindings) throw new Error('PPTX chart series order no longer matches');
    const id = firstChild(current, 'idx'), position = firstChild(current, 'order');
    if (!id || !position) throw new Error('PPTX chart series identity is incomplete');
    setOoxmlAttribute(id,ooxmlName('','val',''),String(index));
    setOoxmlAttribute(position,ooxmlName('','val',''),String(order));
    const data=edit.bindings?.[order];
    if (data) {
      for (const node of [reference('tx',data.nameFormula,[data.name]),reference('cat',data.categoryFormula,data.categories),
        reference('val',data.valueFormula,data.values,true)]) {
        const original=firstChild(current,node.name.localName);
        if (original) current.children.splice(current.children.indexOf(original),1,node);
        else current.children.push(node);
      }
    }
    return current;
  });
  plot.children=plot.children.filter(node=>!members.includes(node as OoxmlXmlElement));
  plot.children.splice(start,0,...replacements);
}
