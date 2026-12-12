// @ts-nocheck
import { ooxmlElement, ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { attribute, elementChildren, firstChild, insertBeforeNamedChildren, removeNode } from './editorXmlSupport.js';

const filterNamespace = 'http://schemas.microsoft.com/office/drawing/2012/chart';
const filterUri = '{02D57815-91ED-43cb-92C2-25804820EDAC}';
const names = {
  areaChart: 'filteredAreaSeries', area3DChart: 'filteredAreaSeries',
  barChart: 'filteredBarSeries', bar3DChart: 'filteredBarSeries',
  lineChart: 'filteredLineSeries', line3DChart: 'filteredLineSeries',
  scatterChart: 'filteredScatterSeries', radarChart: 'filteredRadarSeries',
  bubbleChart: 'filteredBubbleSeries', surfaceChart: 'filteredSurfaceSeries', surface3DChart: 'filteredSurfaceSeries',
};
const seriesIndex = (series, fallback) => Number(attribute(firstChild(series, 'idx'), 'val') ?? fallback);
const seriesOrder = (series, fallback) => Number(attribute(firstChild(series, 'order'), 'val') ?? fallback);

function filteredRecords(plot) {
  const name = names[plot?.name.localName];
  if (!name) return [];
  return elementChildren(firstChild(plot, 'extLst'), 'ext').flatMap(extension => {
    if (attribute(extension, 'uri')?.toUpperCase() !== filterUri.toUpperCase()) return [];
    return elementChildren(extension, name).flatMap(wrapper => {
      if (wrapper.name.namespaceUri !== filterNamespace) return [];
      const member = firstChild(wrapper, 'ser');
      return member ? [{ extension, wrapper, member }] : [];
    });
  });
}

export function pptxFilteredSeriesIndices(plot) {
  return filteredRecords(plot).map(({ member }) => seriesIndex(member)).filter(Number.isSafeInteger).sort((first, second) => first - second);
}

export function pptxChartSeriesNodes(plot) {
  const visible = elementChildren(plot, 'ser');
  const filtered = filteredRecords(plot);
  if (!filtered.length) return visible;
  return [...visible, ...filtered.map(({ member }) => member)]
    .map((series, order) => ({ series, order: seriesOrder(series, order) }))
    .sort((first, second) => first.order - second.order).map(({ series }) => series);
}

export function canFilterPptxChartSeries(plot) {
  if (plot?.name.namespaceUri !== OOXML_NAMESPACE.chart || !names[plot.name.localName]) return false;
  const members = pptxChartSeriesNodes(plot);
  const ids = members.map(member => seriesIndex(member));
  return members.length > 1 && ids.every(id => Number.isSafeInteger(id) && id >= 0) && new Set(ids).size === ids.length;
}

// MS-ODRAWXML Filtering keeps the removed series under the plot's extension list.
export function writePptxChartSeriesFilter(plot, hiddenIndices) {
  if (!canFilterPptxChartSeries(plot)) throw new Error('PPTX chart does not support series filters');
  const pending = new Set(hiddenIndices);
  const members = pptxChartSeriesNodes(plot);
  if (pending.size >= members.length || [...pending].some(id => !members.some(member => seriesIndex(member) === id))) {
    throw new Error('PPTX chart filter must leave at least one valid series visible');
  }
  const chartElement = (local, children = [], attributes = []) =>
    ooxmlElement(ooxmlName(plot.name.prefix, local, plot.name.namespaceUri), attributes, children);
  const filterElement = (local, children = [], attributes = []) =>
    ooxmlElement(ooxmlName('c15', local, filterNamespace), attributes, children);
  let list = firstChild(plot, 'extLst');
  for (const { extension, wrapper, member } of filteredRecords(plot)) {
    if (pending.has(seriesIndex(member))) continue;
    const series = chartElement('ser', member.children, member.attributes);
    const after = elementChildren(plot, 'ser').find(node => seriesOrder(node, Infinity) > seriesOrder(series, Infinity));
    if (after) plot.children.splice(plot.children.indexOf(after), 0, series);
    else insertBeforeNamedChildren(plot, series, [
      'dLbls', 'gapWidth', 'gapDepth', 'overlap', 'serLines', 'dropLines', 'hiLowLines', 'upDownBars',
      'marker', 'smooth', 'axId', 'extLst',
    ]);
    removeNode(extension, wrapper);
    if (!elementChildren(extension).length) removeNode(list, extension);
  }
  for (const series of elementChildren(plot, 'ser')) {
    if (!pending.has(seriesIndex(series))) continue;
    if (!list) {
      list = chartElement('extLst');
      plot.children.push(list);
    }
    const member = filterElement('ser', series.children, series.attributes);
    const wrapper = filterElement(names[plot.name.localName], [member], [
      { name: ooxmlName('xmlns', 'c15', OOXML_NAMESPACE.xmlns), value: filterNamespace },
    ]);
    const extension = chartElement('ext', [wrapper], [{ name: ooxmlName('', 'uri', ''), value: filterUri }]);
    list.children.push(extension);
    removeNode(plot, series);
  }
  if (list && !elementChildren(list).length) removeNode(plot, list);
}
