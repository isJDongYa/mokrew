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
import type { OoxmlXmlAttribute, OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { ooxmlElement, ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { attribute, elementChildren, elementChildrenInNamespace, firstChildInNamespace, insertBeforeNamedChildren, removeNode } from './editorXmlSupport.js';

const filterNamespace = 'http://schemas.microsoft.com/office/drawing/2012/chart';
const filterUri = '{02D57815-91ED-43cb-92C2-25804820EDAC}';
const names: Readonly<Record<string, string>> = {
  areaChart: 'filteredAreaSeries', area3DChart: 'filteredAreaSeries',
  doughnutChart: 'filteredPieSeries', pieChart: 'filteredPieSeries', pie3DChart: 'filteredPieSeries', ofPieChart: 'filteredPieSeries',
  barChart: 'filteredBarSeries', bar3DChart: 'filteredBarSeries',
  lineChart: 'filteredLineSeries', line3DChart: 'filteredLineSeries',
  scatterChart: 'filteredScatterSeries', radarChart: 'filteredRadarSeries',
  bubbleChart: 'filteredBubbleSeries', surfaceChart: 'filteredSurfaceSeries', surface3DChart: 'filteredSurfaceSeries',
};
function seriesNumber(series: OoxmlXmlElement, name: string, fallback: number): number;
function seriesNumber(series: OoxmlXmlElement, name: string, fallback?: number): number | undefined;
function seriesNumber(series: OoxmlXmlElement, name: string, fallback?: number): number | undefined {
  const raw = attribute(firstChildInNamespace(series, name, OOXML_NAMESPACE.chart), 'val')?.trim();
  if (raw === undefined) return fallback;
  return /^\+?\d+$/u.test(raw) && Number(raw) <= 4294967295 ? Number(raw) : undefined;
}
function seriesIndex(series: OoxmlXmlElement): number | undefined;
function seriesIndex(series: OoxmlXmlElement, fallback: number): number;
function seriesIndex(series: OoxmlXmlElement, fallback?: number): number | undefined {
  return seriesNumber(series, 'idx', fallback);
}
function seriesOrder(series: OoxmlXmlElement): number | undefined;
function seriesOrder(series: OoxmlXmlElement, fallback: number): number;
function seriesOrder(series: OoxmlXmlElement, fallback?: number): number | undefined {
  return seriesNumber(series, 'order', fallback);
}
const visibleSeries = (plot: OoxmlXmlElement | undefined) => elementChildrenInNamespace(plot, 'ser', plot?.name.namespaceUri ?? '');

function inspectFilteredRecords(plot: OoxmlXmlElement | undefined) {
  const name = plot && names[plot.name.localName];
  if (!name || plot?.name.namespaceUri !== OOXML_NAMESPACE.chart) return { records: [] };
  const list = firstChildInNamespace(plot, 'extLst', OOXML_NAMESPACE.chart);
  let issue: 'invalid-filter-member' | undefined;
  const candidates = elementChildrenInNamespace(list, 'ext', OOXML_NAMESPACE.chart).flatMap(extension => {
    if (attribute(extension, 'uri')?.toUpperCase() !== filterUri.toUpperCase()) return [];
    return elementChildrenInNamespace(extension, name, filterNamespace).flatMap(wrapper => {
      const [member, extra] = elementChildren(wrapper);
      if (extra || member?.name.namespaceUri !== filterNamespace || member.name.localName !== 'ser'
          || seriesIndex(member) === undefined || seriesOrder(member) === undefined) {
        issue = 'invalid-filter-member';
        return [];
      }
      return [{ extension, wrapper, member }];
    });
  });
  if (!candidates.length) return { records: [], issue };
  // A malformed hidden copy must never hide the real visible series with the
  // same idx. Ambiguous members stay in the source part for lossless saving.
  const indices = new Map<number | undefined, number>(), orders = new Map<number | undefined, number>();
  const count = (map: Map<number | undefined, number>, key: number | undefined) => map.set(key, (map.get(key) ?? 0) + 1);
  for (const member of [...visibleSeries(plot), ...candidates.map(item => item.member)]) {
    count(indices, seriesIndex(member));
    count(orders, seriesOrder(member));
  }
  const records = candidates.filter(({member}) => indices.get(seriesIndex(member)) === 1 && orders.get(seriesOrder(member)) === 1);
  return { records, issue: records.length !== candidates.length ? 'duplicate-filter-binding' as const : issue };
}

const filteredRecords = (plot: OoxmlXmlElement | undefined) => inspectFilteredRecords(plot).records;
export const pptxChartFilterIssue = (plot: OoxmlXmlElement | undefined) => inspectFilteredRecords(plot).issue;

export function pptxFilteredSeriesIndices(plot: OoxmlXmlElement | undefined) {
  return filteredRecords(plot).map(({ member }) => seriesIndex(member))
    .filter((value): value is number => typeof value === 'number' && Number.isSafeInteger(value)).sort((first, second) => first - second);
}

export function pptxChartSeriesNodes(plot: OoxmlXmlElement | undefined) {
  const visible = visibleSeries(plot);
  const filtered = filteredRecords(plot);
  if (!filtered.length) return visible;
  return [...visible, ...filtered.map(({ member }) => member)]
    .map((series, order) => ({ series, order: seriesOrder(series, order) }))
    .sort((first, second) => first.order - second.order).map(({ series }) => series);
}

export function canFilterPptxChartSeries(plot: OoxmlXmlElement | undefined) {
  if (plot?.name.namespaceUri !== OOXML_NAMESPACE.chart || !names[plot.name.localName] || pptxChartFilterIssue(plot)) return false;
  const members = pptxChartSeriesNodes(plot);
  const ids = members.map(member => seriesIndex(member));
  const positions = members.map(member => seriesOrder(member));
  return members.length > 1 && [ids,positions].every(items =>
    items.every(value => typeof value === 'number' && Number.isSafeInteger(value)) && new Set(items).size === items.length);
}

// MS-ODRAWXML Filtering keeps the removed series under the plot's extension list.
export function writePptxChartSeriesFilter(plot: OoxmlXmlElement | undefined, hiddenIndices: readonly number[]) {
  const wrapperName = plot && names[plot.name.localName];
  if (!plot || !wrapperName || !canFilterPptxChartSeries(plot)) throw new Error('PPTX chart does not support series filters');
  const pending = new Set(hiddenIndices);
  const members = pptxChartSeriesNodes(plot);
  if (pending.size >= members.length || [...pending].some(id => !members.some(member => seriesIndex(member) === id))) {
    throw new Error('PPTX chart filter must leave at least one valid series visible');
  }
  if (['surfaceChart','surface3DChart'].includes(plot.name.localName) && members.length - pending.size < 2) {
    throw new Error('PPTX surface chart filters must leave at least two series visible');
  }
  const chartElement = (local: string, children: OoxmlXmlNode[] = [], attributes: OoxmlXmlAttribute[] = []) =>
    ooxmlElement(ooxmlName(plot.name.prefix, local, plot.name.namespaceUri), attributes, children);
  const filterElement = (local: string, children: OoxmlXmlNode[] = [], attributes: OoxmlXmlAttribute[] = []) =>
    ooxmlElement(ooxmlName('c15', local, filterNamespace), attributes, children);
  let list = firstChildInNamespace(plot, 'extLst', OOXML_NAMESPACE.chart);
  for (const { extension, wrapper, member } of filteredRecords(plot)) {
    const index = seriesIndex(member);
    if (index !== undefined && pending.has(index)) continue;
    const series = chartElement('ser', member.children, member.attributes);
    const after = visibleSeries(plot).find(node => seriesOrder(node, Infinity) > seriesOrder(series, Infinity));
    if (after) plot.children.splice(plot.children.indexOf(after), 0, series);
    else insertBeforeNamedChildren(plot, series, [
      'dLbls', 'gapWidth', 'gapDepth', 'overlap', 'serLines', 'dropLines', 'hiLowLines', 'upDownBars',
      'marker', 'smooth', 'shape', 'bandFmts', 'bubble3D', 'bubbleScale', 'showNegBubbles', 'sizeRepresents',
      'firstSliceAng', 'holeSize', 'splitType', 'splitPos', 'custSplit', 'secondPieSize', 'axId', 'extLst',
    ]);
    removeNode(extension, wrapper);
    if (!elementChildren(extension).length) removeNode(list, extension);
  }
  for (const series of visibleSeries(plot)) {
    const index = seriesIndex(series);
    if (index === undefined || !pending.has(index)) continue;
    if (!list) {
      list = chartElement('extLst');
      plot.children.push(list);
    }
    const member = filterElement('ser', series.children, series.attributes);
    const wrapper = filterElement(wrapperName, [member], [
      { name: ooxmlName('xmlns', 'c15', OOXML_NAMESPACE.xmlns), value: filterNamespace },
    ]);
    const extension = chartElement('ext', [wrapper], [{ name: ooxmlName('', 'uri', ''), value: filterUri }]);
    list.children.push(extension);
    removeNode(plot, series);
  }
  if (list && !elementChildren(list).length) removeNode(plot, list);
}
