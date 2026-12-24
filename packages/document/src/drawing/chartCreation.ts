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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import type { OoxmlXmlElement, OoxmlXmlNode } from '../opc/ooxml/types.js';
import { ooxmlElement, ooxmlName, serializeOoxmlXml } from '../opc/ooxml/xmlAst.js';
import { createChartWorkbook, officeChartSeriesReferences } from './chartWorkbookCreation.js';
export { CHART_WORKBOOK_TYPE, createChartWorkbook, officeChartSeriesReferences, newChartWorkbookAst, stagedOfficeChartWorksheet } from './chartWorkbookCreation.js';
export type { OfficeChartSeriesData } from './chartWorkbookCreation.js';

import type { OfficeChartSeriesData } from './chartWorkbookCreation.js';

type ChartOptions = {
  profile: { conformance: string; chart: string; drawingml: string; relationshipAttributes: string };
  workbookRelationshipId: string;
  chartType: keyof typeof CHART_TYPES;
  title?: string;
  series: readonly OfficeChartSeriesData[];
  explicitPaint?: boolean;
};

const XMLNS = 'http://www.w3.org/2000/xmlns/';
const CHART_TYPES = Object.freeze({ bar: 'barChart', line: 'lineChart', pie: 'pieChart' });
const COLORS = ['4279B5', 'D27645', '408370', '8A63A1', 'B79C46', '6890A1'];

export function createOfficeChart(options: ChartOptions) {
  const { chart, workbook } = createOfficeChartParts(options);
  return Object.freeze({ chartXml: serializeOoxmlXml(chart), workbook });
}

export function createOfficeChartParts({ profile, workbookRelationshipId, chartType, title = '', series, explicitPaint = false }: ChartOptions, stageWorkbook?: (series: OfficeChartSeriesData[], strict: boolean) => unknown) {
  const typeName = CHART_TYPES[chartType];
  if (!typeName) throw new TypeError(`Office chart type is unsupported: ${chartType}`);
  const values = validateOfficeChartSeries(series);
  const strict = profile.conformance === 'strict';
  const workbook = stageWorkbook ? undefined : createChartWorkbook(values, strict);
  const references = workbook?.references ?? values.map((item, index) => officeChartSeriesReferences(index, item.values.length));
  const c = profile.chart;
  const a = profile.drawingml;
  const chart = ooxmlElement(ooxmlName('c', 'chart', c), [], [chartTitle(c, a, requiredString(title, 'title'))]);
  const plotArea = ooxmlElement(ooxmlName('c', 'plotArea', c), [], [ooxmlElement(ooxmlName('c', 'layout', c))]);
  const plot = ooxmlElement(ooxmlName('c', typeName, c));
  if (chartType === 'bar') plot.children.push(valueElement(c, 'barDir', 'col'), valueElement(c, 'grouping', 'clustered'));
  if (chartType === 'line') plot.children.push(valueElement(c, 'grouping', 'standard'));
  if (chartType === 'pie') plot.children.push(valueElement(c, 'varyColors', '1'));
  plot.children.push(...values.map((item, index) => {
    const child = seriesElement(c, item, index, itemAt(references, index));
    if (explicitPaint) applyOfficeChartSeriesPaint(child, a, chartType, index, item.values.length);
    return child;
  }));
  if (chartType !== 'pie') plot.children.push(valueElement(c, 'axId', '100001'), valueElement(c, 'axId', '100002'));
  plotArea.children.push(plot);
  if (chartType !== 'pie') {
    plotArea.children.push(axis(c, 'catAx', '100001', '100002', 'b'), axis(c, 'valAx', '100002', '100001', 'l'));
  }
  chart.children.push(plotArea);
  if (explicitPaint && (chartType === 'pie' || values.length > 1)) {
    chart.children.push(ooxmlElement(ooxmlName('c', 'legend', c), [], [
      valueElement(c, 'legendPos', chartType === 'pie' ? 'r' : 'b'), valueElement(c, 'overlay', '0'),
    ]));
  }
  chart.children.push(valueElement(c, 'plotVisOnly', '1'), valueElement(c, 'dispBlanksAs', 'gap'));
  const chartSpace = ooxmlElement(ooxmlName('c', 'chartSpace', c), [
    { name: ooxmlName('xmlns', 'c', XMLNS), value: c },
    { name: ooxmlName('xmlns', 'a', XMLNS), value: a },
    { name: ooxmlName('xmlns', 'r', XMLNS), value: profile.relationshipAttributes },
  ], [chart, ooxmlElement(ooxmlName('c', 'externalData', c), [
    { name: ooxmlName('r', 'id', profile.relationshipAttributes), value: workbookRelationshipId },
  ], [valueElement(c, 'autoUpdate', '0')])]);

  return Object.freeze({
    chart: { kind: 'document' as const, declarations: [], children: [chartSpace] },
    workbook: stageWorkbook ? stageWorkbook(values, strict) : workbook?.bytes,
  });
}

export function applyOfficeChartSeriesPaint(series: OoxmlXmlElement, a: string, type: string, index: number, count = 0) {
  const { namespaceUri: c, prefix } = series.name;
  const chartNode = (name: string, children: OoxmlXmlElement[] = []) => ooxmlElement(ooxmlName(prefix, name, c), [], children);
  const color = (index: number) => ooxmlElement(ooxmlName('a', 'solidFill', a), [], [
    ooxmlElement(ooxmlName('a', 'srgbClr', a), [unqualified('val', COLORS[index % COLORS.length])]),
  ]);
  const chartPaint = (name: OoxmlXmlNode): name is OoxmlXmlElement => name.kind === 'element' && name.name.namespaceUri === c && name.name.localName === 'spPr';
  const beforeData = series.children.findIndex(node => node.kind === 'element' && !['idx', 'order', 'tx'].includes(node.name.localName));
  if (type === 'pie') {
    series.children.splice(beforeData, 0, ...Array.from({ length: count }, (_, item) => chartNode('dPt', [
      valueElement(c, 'idx', item), chartNode('spPr', [color(item)]),
    ])));
    return;
  }
  let properties = series.children.find(chartPaint);
  if (!properties) {
    properties = chartNode('spPr');
    series.children.splice(beforeData < 0 ? series.children.length : beforeData, 0, properties);
  }
  const fill = properties.children.find((child): child is OoxmlXmlElement => child.kind === 'element' && child.name.namespaceUri === a
      && ['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'].includes(child.name.localName));
  if (type === 'bar' && !fill) {
    const afterGeometry = properties.children.findIndex(child => child.kind === 'element'
      && ['ln', 'effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst'].includes(child.name.localName));
    properties.children.splice(afterGeometry < 0 ? properties.children.length : afterGeometry, 0, color(index));
  }
  if (type === 'line' && !properties.children.some(child => child.kind === 'element' && child.name.namespaceUri === a && child.name.localName === 'ln')) {
    const line = ooxmlElement(ooxmlName('a', 'ln', a), [unqualified('w', '25400')],
      [fill?.name.localName === 'solidFill' ? structuredClone(fill) : color(index)]);
    const afterLine = properties.children.findIndex(child => child.kind === 'element'
      && ['effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst'].includes(child.name.localName));
    properties.children.splice(afterLine < 0 ? properties.children.length : afterLine, 0, line);
  }
}

function seriesElement(c: string, item: OfficeChartSeriesData, index: number, references: ReturnType<typeof officeChartSeriesReferences>) {
  return ooxmlElement(ooxmlName('c', 'ser', c), [], [
    valueElement(c, 'idx', index),
    valueElement(c, 'order', index),
    ooxmlElement(ooxmlName('c', 'tx', c), [], [seriesReference(c, references.name, [item.name], false)]),
    ooxmlElement(ooxmlName('c', 'cat', c), [], [seriesReference(c, references.categories, item.categories, false)]),
    ooxmlElement(ooxmlName('c', 'val', c), [], [seriesReference(c, references.values, item.values, true)]),
  ]);
}

function seriesReference(c: string, formula: string, values: readonly (number | string)[], numeric: boolean) {
  return ooxmlElement(ooxmlName('c', numeric ? 'numRef' : 'strRef', c), [], [
    textElement('c', 'f', c, formula),
    ooxmlElement(ooxmlName('c', numeric ? 'numCache' : 'strCache', c), [], [
      ...(numeric ? [textElement('c', 'formatCode', c, 'General')] : []),
      valueElement(c, 'ptCount', values.length),
      ...values.map((value, index) => ooxmlElement(ooxmlName('c', 'pt', c), [unqualified('idx', index)], [
        textElement('c', 'v', c, value),
      ])),
    ]),
  ]);
}

function chartTitle(c: string, a: string, value: string) {
  return ooxmlElement(ooxmlName('c', 'title', c), [], [
    ooxmlElement(ooxmlName('c', 'tx', c), [], [
      ooxmlElement(ooxmlName('c', 'rich', c), [], [
        ooxmlElement(ooxmlName('a', 'bodyPr', a)),
        ooxmlElement(ooxmlName('a', 'lstStyle', a)),
        ooxmlElement(ooxmlName('a', 'p', a), [], [
          ooxmlElement(ooxmlName('a', 'r', a), [], [textElement('a', 't', a, value)]),
          ooxmlElement(ooxmlName('a', 'endParaRPr', a)),
        ]),
      ]),
    ]),
  ]);
}

function axis(c: string, kind: string, id: string, cross: string, position: string) {
  return ooxmlElement(ooxmlName('c', kind, c), [], [
    valueElement(c, 'axId', id),
    ooxmlElement(ooxmlName('c', 'scaling', c), [], [valueElement(c, 'orientation', 'minMax')]),
    valueElement(c, 'delete', '0'),
    valueElement(c, 'axPos', position),
    valueElement(c, 'crossAx', cross),
    valueElement(c, 'crosses', 'autoZero'),
  ]);
}

export function validateOfficeChartSeries(value: readonly OfficeChartSeriesData[]): OfficeChartSeriesData[] {
  if (!isList(value) || value.length === 0) throw new TypeError('Office chart series must be a non-empty array');
  return value.map((item: OfficeChartSeriesData, index) => {
    if (!item || typeof item !== 'object' || Array.isArray(item)) throw new TypeError(`Office chart series ${index} must be an object`);
    const name = requiredString(item.name, `series[${index}].name`);
    if (!isList(item.categories) || !isList(item.values) || item.categories.length !== item.values.length || item.values.length === 0) {
      throw new TypeError(`Office chart series ${index} categories and values must be non-empty arrays of equal length`);
    }
    const categories = item.categories.map((entry, valueIndex) => requiredString(entry, `series[${index}].categories[${valueIndex}]`));
    const values = item.values.map((entry, valueIndex) => {
      if (!Number.isFinite(entry)) throw new TypeError(`Office chart series ${index} value ${valueIndex} must be finite`);
      return entry;
    });
    return { name, categories, values };
  });
}

function requiredString(value: string, name: string) {
  if (typeof value !== 'string') throw new TypeError(`Office chart ${name} must be a string`);
  return value;
}

function unqualified(name: string, value: string | number | undefined) {
  return { name: ooxmlName('', name, ''), value: String(value) };
}

function textElement(prefix: string, name: string, namespace: string, value: string | number) {
  return ooxmlElement(ooxmlName(prefix, name, namespace), [], [{ kind: 'text', value: String(value) }]);
}

function valueElement(c: string, name: string, value: string | number) {
  return ooxmlElement(ooxmlName('c', name, c), [unqualified('val', value)]);
}
