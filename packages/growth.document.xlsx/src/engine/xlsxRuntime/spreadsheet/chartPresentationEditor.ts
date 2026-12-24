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
import { isDeepStrictEqual } from 'node:util';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';

import type {OoxmlXmlElement as Element} from '@mokrew/document/opc/ooxml/index';
type ChartContext = { ns: string; prefix: string; root: Element; area: Element };
type Edit = { kind: string; visibleOnly?:boolean; blanks?:string; axisId?: string; seriesIndex?: number; pointIndex?:number; secondary?: boolean;
  minimum?: number | null; maximum?: number | null; logarithmicBase?: number | null; position?: string; showValue?: boolean;
  showCategory?: boolean; errorType?:string; amount?: number; endCaps?: boolean };

const valueAxes = ['catAx', 'dateAx', 'valAx', 'serAx'];
const dualAxisPlots = new Set(['barChart', 'lineChart', 'areaChart']);
const labelPlots = new Set([...dualAxisPlots, 'scatterChart', 'radarChart', 'stockChart', 'pieChart']);
const errorPlots = new Set([...dualAxisPlots, 'scatterChart', 'bubbleChart']);
const labelPositions = new Set(['ctr', 'inBase', 'inEnd', 'outEnd', 't', 'b', 'l', 'r', 'bestFit']);
const legendPositions = new Set(['b', 't', 'l', 'r']);

export function editChartPresentation(chart: ChartContext, edit: Edit): void {
  const { ns, prefix, root, area } = chart;
  const child = (parent: Element | undefined, local: string) => parent && firstOoxmlElement(parent, ns, local);
  const children = (parent: Element, local?: string) => childOoxmlElements(parent, ns, local);
  const attr = (element: Element | undefined, name = 'val') => getOoxmlAttribute(element, '', name);
  const value = (element: Element | undefined, name: string) => attr(child(element, name));
  const set = (element: Element, value: string | number) => setOoxmlAttribute(element, ooxmlName('', 'val', ''), String(value));
  const node = (local: string, val?: string | number, parts: Element[] = []): Element => {
    const attrs = val === undefined ? [] : [{ name: ooxmlName('', 'val', ''), value: String(val) }];
    return ooxmlElement(ooxmlName(prefix, local, ns), attrs, parts);
  };

  function replace(parent: Element, local: string, replacement: Element | undefined, following: string[]) {
    const current = child(parent, local);
    if (current) parent.children.splice(parent.children.indexOf(current), 1, ...(replacement ? [replacement] : []));
    else if (replacement) {
      const next = children(parent).find(element => following.includes(element.name.localName));
      parent.children.splice(next ? parent.children.indexOf(next) : parent.children.length, 0, replacement);
    }
  }
  function requireSeries(supported: ReadonlySet<string>) {
    const matches = children(area).filter(plot => supported.has(plot.name.localName)).flatMap(plot =>
      children(plot, 'ser').filter(series => Number(value(series, 'idx')) === edit.seriesIndex).map(series => ({ plot, series })));
    if (matches.length !== 1) throw new Error('XLSX chart edit needs one compatible data series');
    return itemAt(matches, 0);
  }

  const axes = children(area).filter(axis => valueAxes.includes(axis.name.localName));
  if (edit.kind === 'sheet.setChartSecondaryAxis') {
    if (typeof edit.secondary !== 'boolean') throw new Error('XLSX secondary axis requires an explicit boolean');
    const { plot, series } = requireSeries(dualAxisPlots);
    if (plot.name.localName === 'barChart' && value(plot, 'barDir') === 'bar') throw new Error('XLSX secondary axis needs a vertical chart');
    const bound = children(plot, 'axId');
    if (bound.length !== 2) throw new Error('XLSX chart series needs two bound axes');
    const binding = new Set(bound.map(axis => attr(axis)));
    const cross = (axis: Element | undefined) => axes.find(item => ['catAx', 'dateAx'].includes(item.name.localName)
      && value(item, 'axId') === value(axis, 'crossAx'));
    const current = axes.find(axis => axis.name.localName === 'valAx' && binding.has(value(axis, 'axId')));
    const category = cross(current);
    const currentPosition = value(current, 'axPos');
    if (!category || !current || !['l', 'r'].includes(currentPosition ?? '') || !binding.has(value(category, 'axId'))
      || new Set(axes.map(axis => value(axis, 'axId'))).size !== axes.length)
      throw new Error('XLSX series has an ambiguous or missing axis crossing');
    if (currentPosition === (edit.secondary ? 'r' : 'l')) return;
    const candidates = axes.filter(axis => axis.name.localName === 'valAx' && value(axis, 'axPos') === (edit.secondary ? 'r' : 'l'));
    const [selected] = candidates;
    if (candidates.length > 1 || (selected && (!cross(selected) || !value(selected, 'axId'))))
      throw new Error('XLSX target value axis does not have a unique category axis');
    let categoryId = value(selected, 'crossAx');
    let valueId = value(selected, 'axId');
    if (!valueId || !categoryId) {
      if (!edit.secondary || !current) throw new Error('XLSX primary value axis is unavailable');
      const next = Math.max(0, ...axes.map(axis => Number(value(axis, 'axId')) || 0)) + 1;
      if (next > 0xfffffffe) throw new Error('XLSX chart axis identifiers are full');
      categoryId = String(next);
      valueId = String(next + 1);
      const axis = (local: string, id: string, opposite: string, position: string, hidden: boolean) => node(local, undefined, [
        node('axId', id), node('scaling', undefined, [node('orientation', 'minMax')]), node('delete', Number(hidden)),
        node('axPos', position), node('crossAx', opposite), node('crosses', 'max'),
      ]);
      const following = children(area).find(element => ['dTable', 'spPr', 'extLst'].includes(element.name.localName));
      area.children.splice(following ? area.children.indexOf(following) : area.children.length, 0,
        axis(category.name.localName, categoryId, valueId, 'b', true), axis('valAx', valueId, categoryId, 'r', false));
    }
    const settings = (plot: Element) => ({...plot, children:plot.children.filter(item =>
      item.kind !== 'element' || item.name.namespaceUri !== ns || !['ser','axId'].includes(item.name.localName))});
    const compatible = children(area, plot.name.localName).filter(candidate => {
      const ids = children(candidate, 'axId').map(id => attr(id));
      return candidate !== plot && ids.length === 2 && ids[0] === categoryId && ids[1] === valueId &&
        children(candidate, 'ser').length && isDeepStrictEqual(settings(candidate), settings(plot));
    });
    let target = plot;
    // Rejoin a plot split by this edit only if it still has the same formatting.
    if (compatible.length === 1) {
      target = itemAt(compatible, 0);
      const group = children(target, 'ser');
      const next = group.find(item => Number(value(item, 'order')) > Number(value(series, 'order')));
      const slot = next ? target.children.indexOf(next) : target.children.indexOf(itemAt(group, group.length - 1)) + 1;
      target.children.splice(slot, 0, series);
      plot.children.splice(plot.children.indexOf(series), 1);
      if (!children(plot, 'ser').length) area.children.splice(area.children.indexOf(plot), 1);
    } else if (children(plot, 'ser').length > 1) {
      const copy = structuredClone(plot);
      copy.children = copy.children.filter(item => item.kind !== 'element' || item.name.localName !== 'ser'
        || Number(value(item, 'idx')) === edit.seriesIndex);
      plot.children.splice(plot.children.indexOf(series), 1);
      area.children.splice(area.children.indexOf(plot) + 1, 0, copy);
      target = copy;
    }
    const [first, second] = children(target, 'axId');
    if (!first || !second) throw new Error('Missing XLSX chart axis identifiers');
    set(first, categoryId);
    set(second, valueId);
    if (!edit.secondary) {
      // A second plot or a shared category axis can still own either reference.
      const used = new Set(children(area).flatMap(plot => plot.name.localName.endsWith('Chart')
        ? children(plot, 'axId').map(axis => attr(axis)) : []));
      const unused = axes.filter(axis => binding.has(value(axis, 'axId')) && !used.has(value(axis, 'axId')));
      if (axes.some(axis => !unused.includes(axis) && unused.some(old => value(old, 'axId') === value(axis, 'crossAx'))))
        throw new Error('XLSX chart cannot leave a dangling axis crossing');
      area.children = area.children.filter(item => item.kind !== 'element' || !unused.includes(item));
    }
    return;
  }
  if (edit.kind === 'sheet.setChartAxisScale') {
    const matches = axes.filter(item => item.name.localName === 'valAx' && value(item, 'axId') === edit.axisId);
    const scaling = matches.length === 1 && child(matches[0], 'scaling');
    if (!scaling) throw new Error('XLSX value axis scale was not found');
    if (edit.minimum === undefined && edit.maximum === undefined && edit.logarithmicBase === undefined)
      throw new Error('XLSX value axis requires a bound or a logarithmic base');
    for (const value of [edit.minimum, edit.maximum]) {
      if (value !== null && value !== undefined && !Number.isFinite(value)) throw new Error('XLSX value axis bound must be finite');
    }
    const minimum = edit.minimum === null ? undefined : edit.minimum ?? value(scaling, 'min');
    const maximum = edit.maximum === null ? undefined : edit.maximum ?? value(scaling, 'max');
    if (minimum !== undefined && maximum !== undefined && Number(minimum) >= Number(maximum))
      throw new Error('XLSX value axis maximum must be greater than its minimum');
    const prior = value(scaling, 'logBase');
    const base = edit.logarithmicBase === undefined && prior !== undefined ? Number(prior) : edit.logarithmicBase;
    if (base != null) {
      if (!Number.isFinite(base) || base < 2 || base > 1000)
        throw new Error('XLSX logarithmic base must be between 2 and 1000');
      if ([minimum, maximum].some(bound => bound !== undefined && !(Number(bound) > 0)))
        throw new Error('XLSX logarithmic bounds must be positive');
    }
    if (edit.logarithmicBase !== undefined)
      replace(scaling, 'logBase', edit.logarithmicBase === null ? undefined : node('logBase', edit.logarithmicBase), ['orientation', 'max', 'min', 'extLst']);
    if (edit.maximum !== undefined) replace(scaling, 'max', edit.maximum === null ? undefined : node('max', edit.maximum), ['min', 'extLst']);
    if (edit.minimum !== undefined) replace(scaling, 'min', edit.minimum === null ? undefined : node('min', edit.minimum), ['extLst']);
    return;
  }
  if (edit.kind==='sheet.setChartDisplay') {
    const container=child(root,'chart');
    if (!container||typeof edit.visibleOnly!=='boolean'||!edit.blanks||!['gap','zero','span'].includes(edit.blanks))
      throw new Error('Invalid chart display settings');
    replace(container,'plotVisOnly',node('plotVisOnly',edit.visibleOnly?'1':'0'),['dispBlanksAs','showDLblsOverMax','extLst']);
    replace(container,'dispBlanksAs',node('dispBlanksAs',edit.blanks),['showDLblsOverMax','extLst']);
    return;
  }
  if (edit.kind === 'sheet.setChartLegend') {
    const container = child(root, 'chart');
    if (!container || !edit.position || edit.position !== 'none' && !legendPositions.has(edit.position))
      throw new Error('XLSX chart legend position is invalid');
    const legend = child(container, 'legend');
    if (edit.position === 'none') replace(container, 'legend', undefined, []);
    else if (legend) replace(legend, 'legendPos', node('legendPos', edit.position), ['legendEntry', 'layout', 'overlay', 'spPr', 'txPr', 'extLst']);
    else replace(container, 'legend', node('legend', undefined, [node('legendPos', edit.position)]), ['plotVisOnly', 'dispBlanksAs', 'showDLblsOverMax', 'extLst']);
    return;
  }
  if (edit.kind === 'sheet.setChartDataLabels') {
    const { series, plot } = requireSeries(labelPlots);
    if (edit.position === 'inBase' && plot.name.localName !== 'barChart')
      throw new Error('XLSX inside-base labels require a bar chart');
    if (!edit.position || !labelPositions.has(edit.position) || typeof edit.showValue !== 'boolean' || typeof edit.showCategory !== 'boolean')
      throw new Error('XLSX chart data-label settings are invalid');
    let labels = child(series, 'dLbls');
    if (!labels) {
      labels = node('dLbls');
      replace(series, 'dLbls', labels, ['trendline', 'errBars', 'cat', 'val', 'xVal', 'yVal', 'bubbleSize', 'smooth', 'extLst']);
    }
    if(edit.pointIndex!==undefined){
      const matches=children(labels,'dLbl').filter(n=>Number(value(n,'idx'))===edit.pointIndex);
      if(matches.length>1)throw new Error('点标签索引不唯一。');
      const item=matches[0]??node('dLbl',undefined,[node('idx',edit.pointIndex)]);
      if(!matches.length)labels.children.unshift(item);
      if(!edit.showValue&&!edit.showCategory){
        // CT_DLbl chooses either deletion or a complete label property group.
        const idx=child(item,'idx');
            if(!idx)throw new Error('Missing XLSX chart series index');
        item.children=[idx,node('delete',1),...children(item,'extLst')];
        return;
      }
      replace(item,'delete',undefined,[]);
      labels=item;
    }
    replace(labels, 'delete', undefined, []);
    replace(labels, 'dLblPos', node('dLblPos', edit.position), ['showLegendKey', 'showVal', 'showCatName', 'showSerName', 'showPercent', 'showBubbleSize', 'separator', 'showLeaderLines', 'leaderLines', 'extLst']);
    replace(labels, 'showVal', node('showVal', Number(edit.showValue)), ['showCatName', 'showSerName', 'showPercent', 'showBubbleSize', 'separator', 'showLeaderLines', 'leaderLines', 'extLst']);
    replace(labels, 'showCatName', node('showCatName', Number(edit.showCategory)), ['showSerName', 'showPercent', 'showBubbleSize', 'separator', 'showLeaderLines', 'leaderLines', 'extLst']);
    return;
  }
  if (edit.kind !== 'sheet.setChartErrorBars') throw new Error('XLSX chart presentation edit is unavailable');
  const { series } = requireSeries(errorPlots);
  const type=edit.errorType??'fixedVal';
  if(!['fixedVal','stdDev','stdErr','percentage'].includes(type))throw new Error('不支持的误差量类型。');
  if (type!=='stdErr'&&(edit.amount===undefined || !Number.isFinite(edit.amount) || edit.amount < 0)) throw new Error('XLSX error-bar value must be a nonnegative finite number');
  if (edit.endCaps !== undefined && typeof edit.endCaps !== 'boolean') throw new Error('Invalid XLSX error-bar end caps');
  const bars = children(series, 'errBars').filter(item => value(item, 'errDir') !== 'x');
  const [current] = bars;
  if (bars.length > 1 || child(current, 'plus') || child(current, 'minus'))
    throw new Error('XLSX custom error-bar references cannot be replaced with a fixed amount');
  const error = node('errBars', undefined, [node('errDir', 'y'), node('errBarType', 'both'), node('errValType', type),
    node('noEndCap', Number(edit.endCaps === false)), ...(type==='stdErr'?[]:[node('val', edit.amount)]),
    ...(current ? children(current).filter(item => ['spPr', 'extLst'].includes(item.name.localName)) : [])]);
  if (current) series.children.splice(series.children.indexOf(current), 1, error);
  else {
    const tail = children(series).find(element => ['cat', 'val', 'xVal', 'yVal', 'bubbleSize', 'smooth', 'shape', 'extLst'].includes(element.name.localName));
    series.children.splice(tail ? series.children.indexOf(tail) : series.children.length, 0, error);
  }
}
