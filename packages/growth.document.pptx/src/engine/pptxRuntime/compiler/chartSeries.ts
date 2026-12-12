// @ts-nocheck
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { cloneOoxmlNode, ooxmlElement, ooxmlName, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import type { PptxChartSourceEdit } from '../ast/chartSources.js';
import { chartCacheElement, isolatedChart, replaceChartCache } from '../presentation/editorChart.js';
import { CATEGORY_VALUE_CHARTS } from '../presentation/editorConstants.js';
import { attribute, elementChildren, firstChild, setElementText } from '../presentation/editorXmlSupport.js';
import { pptxSeriesCategories } from '../presentation/chartTypes.js';
import { pptxChartSeriesNodes } from '../presentation/chartSeriesFilter.js';

export function writePptxChartSeries(entries: Map<string, Uint8Array>, edit: PptxChartSourceEdit): void {
  const { part, document, plotArea } = isolatedChart(entries, edit);
  const plots = elementChildren(plotArea).filter(({ name }) => /Chart$/u.test(name.localName));
  const [plot] = plots;
  if (plots.length !== 1 || !CATEGORY_VALUE_CHARTS.has(plot.name.localName)) {
    throw new Error('PPTX chart source edit requires one category/value plot');
  }
  if (edit.kind === 'insertChartSeries') insertSeries(plot, edit);
  else {
    const series = pptxChartSeriesNodes(plot).find((node, position) =>
      Number(attribute(firstChild(node, 'idx'), 'val') ?? position) === edit.seriesIndex);
    if (!series) throw new Error(`PPTX chart series was not found: ${edit.seriesIndex}`);
    const source = firstChild(firstChild(series, 'val'), 'numRef');
    const formula = firstChild(source, 'f');
    if (!formula || !firstChild(source, 'numCache')) throw new Error('PPTX chart numeric cache changed before writeback');
    setElementText(formula, edit.formula);
    replaceChartCache(source, edit.values, 'number', source.name.prefix, source.name.namespaceUri);
  }
  writeArchiveText(entries, part, serializeOoxmlXml(document));
}

function insertSeries(plot, edit: Extract<PptxChartSourceEdit, { kind: 'insertChartSeries' }>): void {
  const category = pptxSeriesCategories(plot);
  if (!category || category.categoryCount !== edit.values.length) {
    throw new Error('PPTX chart series insertion requires an unstacked plot with a shared local category range');
  }
  if (category.source.some(series => Number(attribute(firstChild(series, 'idx'), 'val')) === edit.seriesIndex
    || Number(attribute(firstChild(series, 'order'), 'val')) === edit.order)) {
    throw new Error('PPTX chart series identity already exists');
  }
  const { prefix, namespaceUri } = plot.name;
  const node = (local, children = [], attrs = []) => ooxmlElement(ooxmlName(prefix, local, namespaceUri), attrs, children);
  const identity = (field, value) => node(field, [], [{ name: ooxmlName('', 'val', ''), value: String(value) }]);
  const link = (owner, ref, formula, cache, values, type) => node(owner, [node(ref, [
    node('f', [{ kind: 'text', value: formula }]), chartCacheElement(cache, values, type, prefix, namespaceUri),
  ])]);
  const series = node('ser', [
    identity('idx', edit.seriesIndex), identity('order', edit.order),
    link('tx', 'strRef', edit.nameFormula, 'strCache', [edit.name], 'string'),
    cloneOoxmlNode(category.categories), link('val', 'numRef', edit.valueFormula, 'numCache', edit.values, 'number'),
  ]);
  plot.children.splice(plot.children.indexOf(elementChildren(plot, 'ser').at(-1)) + 1, 0, series);
}
