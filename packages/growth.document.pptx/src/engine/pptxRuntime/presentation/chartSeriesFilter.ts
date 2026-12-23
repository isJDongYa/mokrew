import type { OoxmlXmlAttribute, OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { ooxmlElement, ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { attribute, elementChildren, elementChildrenInNamespace, firstChildInNamespace, insertBeforeNamedChildren, removeNode } from './editorXmlSupport.js';

const filterNamespace = 'http://schemas.microsoft.com/office/drawing/2012/chart';
const filterUri = '{02D57815-91ED-43cb-92C2-25804820EDAC}';
const names = {
  areaChart: 'filteredAreaSeries', area3DChart: 'filteredAreaSeries',
  doughnutChart: 'filteredPieSeries', pieChart: 'filteredPieSeries', pie3DChart: 'filteredPieSeries', ofPieChart: 'filteredPieSeries',
  barChart: 'filteredBarSeries', bar3DChart: 'filteredBarSeries',
  lineChart: 'filteredLineSeries', line3DChart: 'filteredLineSeries',
  scatterChart: 'filteredScatterSeries', radarChart: 'filteredRadarSeries',
  bubbleChart: 'filteredBubbleSeries', surfaceChart: 'filteredSurfaceSeries', surface3DChart: 'filteredSurfaceSeries',
};
function seriesNumber(series: OoxmlXmlElement, name: string, fallback: any) {
  const raw = attribute(firstChildInNamespace(series, name, OOXML_NAMESPACE.chart), 'val')?.trim();
  if (raw === undefined) return fallback;
  return /^\+?\d+$/u.test(raw) && Number(raw) <= 4294967295 ? Number(raw) : undefined;
}
const seriesIndex = (series: OoxmlXmlElement, fallback?: any) => seriesNumber(series, 'idx', fallback);
const seriesOrder = (series: OoxmlXmlElement, fallback?: number) => seriesNumber(series, 'order', fallback);
const visibleSeries = (plot: OoxmlXmlElement) => elementChildrenInNamespace(plot, 'ser', plot?.name.namespaceUri);

function inspectFilteredRecords(plot: OoxmlXmlElement) {
  const name = names[plot?.name.localName as keyof typeof names];
  if (!name || plot?.name.namespaceUri !== OOXML_NAMESPACE.chart) return { records: [] };
  const list = firstChildInNamespace(plot, 'extLst', OOXML_NAMESPACE.chart);
  let issue;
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
  const indices = new Map(), orders = new Map();
  const count = (map: Map<string, any>, key: string) => map.set(key, (map.get(key) ?? 0) + 1);
  for (const member of [...visibleSeries(plot), ...candidates.map(item => item.member)]) {
    count(indices, seriesIndex(member));
    count(orders, seriesOrder(member));
  }
  const records = candidates.filter(({member}) => indices.get(seriesIndex(member)) === 1 && orders.get(seriesOrder(member)) === 1);
  return { records, issue: records.length !== candidates.length ? 'duplicate-filter-binding' : issue };
}

const filteredRecords = (plot: any) => inspectFilteredRecords(plot).records;
export const pptxChartFilterIssue = (plot: OoxmlXmlElement | undefined) => inspectFilteredRecords(plot!).issue;

export function pptxFilteredSeriesIndices(plot: OoxmlXmlElement | undefined) {
  return filteredRecords(plot).map(({ member }) => seriesIndex(member)).filter(Number.isSafeInteger).sort((first, second) => first - second);
}

export function pptxChartSeriesNodes(plot: any) {
  const visible = visibleSeries(plot);
  const filtered = filteredRecords(plot);
  if (!filtered.length) return visible;
  return [...visible, ...filtered.map(({ member }) => member)]
    .map((series, order) => ({ series, order: seriesOrder(series, order) }))
    .sort((first, second) => first.order - second.order).map(({ series }) => series);
}

export function canFilterPptxChartSeries(plot: OoxmlXmlElement | undefined) {
  if (plot?.name.namespaceUri !== OOXML_NAMESPACE.chart || !names[plot.name.localName as keyof typeof names] || pptxChartFilterIssue(plot)) return false;
  const members = pptxChartSeriesNodes(plot);
  const ids = members.map(member => seriesIndex(member));
  const positions = members.map(member => seriesOrder(member));
  return members.length > 1 && [ids,positions].every(items =>
    items.every(Number.isSafeInteger) && new Set(items).size === items.length);
}

// MS-ODRAWXML Filtering keeps the removed series under the plot's extension list.
export function writePptxChartSeriesFilter(plot: OoxmlXmlElement | undefined, hiddenIndices: readonly any[]) {
  if (!canFilterPptxChartSeries(plot)) throw new Error('PPTX chart does not support series filters');
  const pending = new Set(hiddenIndices);
  const members = pptxChartSeriesNodes(plot);
  if (pending.size >= members.length || [...pending].some(id => !members.some(member => seriesIndex(member) === id))) {
    throw new Error('PPTX chart filter must leave at least one valid series visible');
  }
  if (['surfaceChart','surface3DChart'].includes(plot!.name.localName) && members.length - pending.size < 2) {
    throw new Error('PPTX surface chart filters must leave at least two series visible');
  }
  const chartElement = (local: string, children: OoxmlXmlNode[] = [], attributes: OoxmlXmlAttribute[] = []) =>
    ooxmlElement(ooxmlName(plot!.name.prefix, local, plot!.name.namespaceUri), attributes, children);
  const filterElement = (local: string, children: OoxmlXmlNode[] = [], attributes: OoxmlXmlAttribute[] = []) =>
    ooxmlElement(ooxmlName('c15', local, filterNamespace), attributes, children);
  let list = firstChildInNamespace(plot, 'extLst', OOXML_NAMESPACE.chart);
  for (const { extension, wrapper, member } of filteredRecords(plot)) {
    if (pending.has(seriesIndex(member))) continue;
    const series = chartElement('ser', member.children, member.attributes);
    const after = visibleSeries(plot!).find(node => seriesOrder(node, Infinity) > seriesOrder(series, Infinity));
    if (after) plot!.children.splice(plot!.children.indexOf(after), 0, series);
    else insertBeforeNamedChildren(plot!, series, [
      'dLbls', 'gapWidth', 'gapDepth', 'overlap', 'serLines', 'dropLines', 'hiLowLines', 'upDownBars',
      'marker', 'smooth', 'shape', 'bandFmts', 'bubble3D', 'bubbleScale', 'showNegBubbles', 'sizeRepresents',
      'firstSliceAng', 'holeSize', 'splitType', 'splitPos', 'custSplit', 'secondPieSize', 'axId', 'extLst',
    ]);
    removeNode(extension, wrapper);
    if (!elementChildren(extension).length) removeNode(list, extension);
  }
  for (const series of visibleSeries(plot!)) {
    if (!pending.has(seriesIndex(series))) continue;
    if (!list) {
      list = chartElement('extLst');
      plot!.children.push(list);
    }
    const member = filterElement('ser', series.children, series.attributes);
    const wrapper = filterElement(names[plot!.name.localName as keyof typeof names], [member], [
      { name: ooxmlName('xmlns', 'c15', OOXML_NAMESPACE.xmlns), value: filterNamespace },
    ]);
    const extension = chartElement('ext', [wrapper], [{ name: ooxmlName('', 'uri', ''), value: filterUri }]);
    list.children.push(extension);
    removeNode(plot, series);
  }
  if (list && !elementChildren(list).length) removeNode(plot, list);
}
