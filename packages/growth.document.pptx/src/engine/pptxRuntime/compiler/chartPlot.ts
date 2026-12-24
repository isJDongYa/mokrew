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
import { pptxSeriesColors as colors } from '@mokrew/pptx-shared/pptx-chart-types';
import { createChartWorkbook } from '@mokrew/document/drawing/chart-creation';
import { ooxmlName, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import type { PptxNewChart } from '../ast/chartSpecification.js';
import { chartCacheElement } from '../presentation/editorChart.js';

type Profile = { chart: string; drawingml: string; relationshipAttributes: string };
type Name = ReturnType<typeof ooxmlName>;
type Attribute = { name: Name; value: string };
type Node = { kind: 'element'; name: Name; attributes: Attribute[]; children: Children };
type Children = (Node | Exclude<import('@mokrew/document/opc/ooxml/index').OoxmlXmlNode, {kind: 'element'}>)[];
const ooxmlElement = (name: Name, attributes: Attribute[] = [], children: Children = []): Node =>
  ({ kind: 'element', name, attributes, children });

export function compilePptxChartPlot(profile: Profile, spec: PptxNewChart, relationshipId: string) {
  const { chartType: type, axes, direction, strict, series, options, xy } = spec;
  const workbook = createChartWorkbook(series, strict, { simpleText: true });
  const attr = (name: string, value: number | string) => ({ name: ooxmlName('', name, ''), value: String(value) });
  const c = (name: string, children: Children = []) => ooxmlElement(ooxmlName('c', name, profile.chart), [], children);
  const a = (name: string, children: Children = []) => ooxmlElement(ooxmlName('a', name, profile.drawingml), [], children);
  const val = (name: string, value: string | number) => ooxmlElement(ooxmlName('c', name, profile.chart), [attr('val', value)]);
  const fill = (color: string) => c('spPr', [a('solidFill', [
    ooxmlElement(ooxmlName('a', 'srgbClr', profile.drawingml), [attr('val', color)]),
  ])]);
  const ref = (name: string, formula: string, values: readonly (number | string)[], numeric: boolean) =>
    c(name, [c(numeric ? 'numRef' : 'strRef', [
      c('f', [{ kind: 'text', value: formula }]),
      { ...chartCacheElement(numeric ? 'numCache' : 'strCache', values, numeric ? 'number' : 'string', 'c', profile.chart), kind: 'element' },
    ])]);
  const percent = (n: number) => strict ? n + '%' : n;
  const plot: Node[] = [];
  if (direction) plot.push(val('barDir', direction));
  if (options.grouping) plot.push(val('grouping', options.grouping));
  if (options.radarStyle) plot.push(val('radarStyle', options.radarStyle));
  if (type === 'scatter') plot.push(val('scatterStyle', 'marker'));
  if (type === 'pie' || type === 'doughnut') plot.push(val('varyColors', 1));
  if (type === 'surface') plot.push(val('wireframe', 0));
  for (const [index, item] of series.entries()) {
    const refs = itemAt(workbook.references, index);
    const parts = [val('idx', index), val('order', index), ref('tx', refs.name, [item.name], false)];
    if (type === 'area' || options.radarStyle === 'filled') parts.push(fill(itemAt(colors, index % colors.length)));
    const marker = type === 'scatter' || options.radarStyle === 'marker' ? 'circle' : options.marker;
    if (marker) parts.push(c('marker', [val('symbol', marker), val('size', 6)]));
    parts.push(ref(xy ? 'xVal' : 'cat', refs.categories, item.categories, xy || type === 'stock'),
      ref(xy ? 'yVal' : 'val', refs.values, item.values, true));
    if (item.bubbleSizes && refs.bubbleSizes) parts.push(ref('bubbleSize', refs.bubbleSizes, item.bubbleSizes, true));
    plot.push(c('ser', parts));
  }
  if (options.showLabels) plot.push(c('dLbls', [val('showVal', 1), val('showCatName', 1)]));
  if (type === 'bar' && (options.grouping === 'stacked' || options.grouping === 'percentStacked')) {
    plot.push(val('overlap', percent(100)));
  }
  if (options.firstSliceAngle !== undefined) plot.push(val('firstSliceAng', options.firstSliceAngle));
  if (options.holeSize !== undefined) plot.push(val('holeSize', percent(options.holeSize)));
  if (options.bubbleScale !== undefined) plot.push(val('bubbleScale', percent(options.bubbleScale)));
  if (options.bandColors) plot.push(c('bandFmts', options.bandColors.map((color, index) => c('bandFmt', [val('idx', index), fill(color)]))));
  if (type === 'stock') {
    plot.push(c('hiLowLines'));
    if (series.length === 4) plot.push(c('upDownBars', [c('upBars', [fill('408370')]), c('downBars', [fill('C25245')])]));
  }
  const area = [c('layout'), c(type + 'Chart', [...plot, ...axes.map(axis => val('axId', axis.id))])];
  const names: Record<string, string> = { category: 'catAx', value: 'valAx', date: 'dateAx', series: 'serAx' };
  for (const axis of axes) {
    const scaling = [val('orientation', 'minMax')];
    if (axis.maximum !== undefined) scaling.push(val('max', axis.maximum));
    if (axis.minimum !== undefined) scaling.push(val('min', axis.minimum));
    const parts = [val('axId', axis.id), c('scaling', scaling), val('delete', 0), val('axPos', axis.position.charAt(0))];
    if (axis.type === 'date') parts.push(ooxmlElement(ooxmlName('c', 'numFmt', profile.chart),
      [attr('formatCode', 'yyyy-mm-dd'), attr('sourceLinked', 0)]));
    parts.push(val('crossAx', axis.crossAxisId), val('crosses', 'autoZero'));
    const axisName = names[axis.type];
    if (!axisName) throw new TypeError('Unsupported chart axis type: ' + axis.type);
    area.push(c(axisName, parts));
  }
  const title = c('title', [c('tx', [c('rich', [a('bodyPr'), a('lstStyle'),
    a('p', [a('r', [a('t', [{ kind: 'text', value: spec.title }])]), a('endParaRPr')])])])]);
  const root = ooxmlElement(ooxmlName('c', 'chartSpace', profile.chart),
    Object.entries({ c: profile.chart, a: profile.drawingml, r: profile.relationshipAttributes }).map(([key, value]) =>
      ({ name: ooxmlName('xmlns', key, 'http://www.w3.org/2000/xmlns/'), value })), [
      c('chart', [title, c('plotArea', area), val('plotVisOnly', 1), val('dispBlanksAs', 'gap')]),
      ooxmlElement(ooxmlName('c', 'externalData', profile.chart),
        [{ name: ooxmlName('r', 'id', profile.relationshipAttributes), value: relationshipId }], [val('autoUpdate', 0)]),
    ]);
  return { chartXml: serializeOoxmlXml({ kind: 'document', declarations: [], children: [root] }), workbook: workbook.bytes };
}
