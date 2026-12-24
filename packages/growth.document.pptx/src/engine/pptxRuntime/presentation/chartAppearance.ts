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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { readPptxNegativeFill } from '../parser/chartLabelExtensions.js';
import { allDescendants, attribute, elementChildren, elementText, firstChild } from './editorXmlSupport.js';

import { pptxSeriesCategories } from './chartTypes.js';
import { pptxChartStyleChoice } from './chartStyleChoice.js';
import { canFilterPptxChartSeries, pptxChartSeriesNodes, pptxFilteredSeriesIndices, pptxChartFilterIssue } from './chartSeriesFilter.js';

export const CHART_DATA_LABEL_XML_FIELDS = { showValue:'showVal',showCategory:'showCatName',showSeries:'showSerName',showLegend:'showLegendKey',
  showPercent:'showPercent',showBubble:'showBubbleSize' };
export const chartTableExtension = 'urn:mokrew:drawingml:chart/hidden-table/1';
export function retainedChartTable(area: OoxmlXmlElement | undefined) {
  const ext = elementChildren(firstChild(area,'extLst'),'ext').find(node => attribute(node,'uri') === chartTableExtension);
  const table = firstChild(ext,'hiddenTable');
  return table?.name.namespaceUri === chartTableExtension ? { ext, table } : undefined;
}

const DATA_TABLE_FLAGS = { horizontal:'showHorzBorder', vertical:'showVertBorder', outline:'showOutline', keys:'showKeys' };
const valueOf = (node: OoxmlXmlElement | undefined, child: string) => attribute(firstChild(node, child), 'val');
function fillColor(node: OoxmlXmlElement) {
  const rgb = firstChild(firstChild(firstChild(node, 'spPr'), 'solidFill'), 'srgbClr');
  const color = attribute(rgb, 'val');
  return color && /^[0-9a-f]{6}$/iu.test(color) ? '#' + color.toUpperCase() : undefined;
}
const boolean = (value: string | undefined) => value == null ? undefined : value === '1' || value === 'true';
const number = (value: string | undefined) => value != null && Number.isFinite(Number(value)) ? Number(value) : undefined;
function compact<T extends object>(input: T): T {
  const output = { ...input };
  for (const key in output) if (output[key] === undefined) delete output[key];
  return output;
}
const plots = (plotArea: OoxmlXmlElement) => elementChildren(plotArea).filter(({ name }) => /Chart$/u.test(name.localName));

export function supportedPlot(area: OoxmlXmlElement | undefined) {
  if (!area) return undefined;
  const match = plots(area);
  if (match.length !== 1) return undefined;
  const [plot] = match;
  if (!plot) return undefined;
  return plot.name.localName === 'lineChart' || (plot.name.localName === 'barChart' && valueOf(plot,'barDir') === 'col') ? plot : undefined;
}

export function chartAxes(area: OoxmlXmlElement | undefined, plot: OoxmlXmlElement | undefined) {
  if (!plot) return {};
  const ids = new Set(elementChildren(plot,'axId').map(child => attribute(child,'val')));
  const nodes = elementChildren(area).filter(node => ids.has(valueOf(node,'axId')));
  return {
    category: nodes.find(node => ['catAx','dateAx'].includes(node.name.localName)),
    value: nodes.find(node => node.name.localName === 'valAx'),
  };
}

export function readChartTitle(node: OoxmlXmlElement | undefined) {
  const source = firstChild(node,'tx');
  const paragraphs = elementChildren(firstChild(source,'rich'),'p');
  if (paragraphs.length) return paragraphs.map(paragraph => allDescendants(paragraph)
    .filter(item => item.name.localName === 't').map(elementText).join('')).join('\n');
  return allDescendants(source).filter(item => item.name.localName === 'v').map(elementText).join(' ');
}

export function editableChartText(node: OoxmlXmlElement | undefined) {
  const text = firstChild(node, 'tx');
  if (!text) return true;
  const runs = allDescendants(firstChild(text, 'rich'));
  return !runs.some(item => item.name.localName === 'fld') && runs.filter(item => item.name.localName === 't').length === 1;
}

function readManualLayout(owner: OoxmlXmlElement | undefined) {
  const manual = firstChild(firstChild(owner,'layout'),'manualLayout');
  return manual && compact({
    target: valueOf(manual,'layoutTarget'), xMode:valueOf(manual,'xMode'), yMode:valueOf(manual,'yMode'),
    wMode:valueOf(manual,'wMode'), hMode:valueOf(manual,'hMode'), x:number(valueOf(manual,'x')),
    y:number(valueOf(manual,'y')), width:number(valueOf(manual,'w')), height:number(valueOf(manual,'h')),
  });
}

function readPointNumberFormat(point: OoxmlXmlElement) {
  const format=firstChild(point,'numFmt');
  if (!format) return;
  return compact({code:attribute(format,'formatCode'),sourceLinked:boolean(attribute(format,'sourceLinked'))});
}

function readLabels(node: OoxmlXmlElement | undefined) {
  if (!node) return undefined;
  const flag = (local: string) => {
    const child = firstChild(node,local);
    return child ? boolean(attribute(child,'val') ?? 'true') : undefined;
  };
  const value = Object.fromEntries(Object.entries(CHART_DATA_LABEL_XML_FIELDS).map(([field,local]) => [field,flag(local)]));
  const separator = firstChild(node,'separator');
  return compact({ ...value, hidden: flag('delete'), position: valueOf(node,'dLblPos'),
    separator: separator && elementText(separator) });
}

function pointCache(series: OoxmlXmlElement) {
  const values = firstChild(series,'val');
  const source = firstChild(values,'numRef') ?? firstChild(values,'numLit');
  return firstChild(source,'numCache') ?? source;
}

function supportsLogScale(axis: OoxmlXmlElement | undefined, plot: OoxmlXmlElement) {
  if (!axis) return false;
  const scaling = firstChild(axis,'scaling');
  const min = valueOf(scaling,'min'), max = valueOf(scaling,'max');
  const points = pptxChartSeriesNodes(plot).map(series => elementChildren(pointCache(series),'pt'));
  const positive = (value: string) => String(value).trim() !== '' && Number.isFinite(Number(value)) && Number(value) > 0;
  return points.length > 0 && [min,max].every(value => value === undefined || positive(value))
    && (min === undefined || max === undefined || Number(min) < Number(max))
    && points.every(series => series.length > 0 && series.every(point => positive(elementText(firstChild(point,'v')))));
}

type ChartPaintInput = {
  color?: string; scheme?: string; transparency?: number;
  schemeTransforms?: readonly { type: string; amount: number }[];
};
type ChartSeriesAnnotations = {
  complexTrend?: boolean;
  trend?: import('../ast/chartAppearance.js').ChartTrend;
  complexErrors?: boolean;
  errors?: import('../ast/chartAppearance.js').ChartErrors;
};

export function readPptxChartAppearance(root: OoxmlXmlElement, area: OoxmlXmlElement | undefined, parsePaint: (node: OoxmlXmlElement) => ChartPaintInput): import('../ast/chartAppearance.js').PptxChartAppearance | undefined {
  const schemePaint = (item: OoxmlXmlElement) => {
    const scheme = firstChild(firstChild(firstChild(item,'spPr'),'solidFill'),'schemeClr');
    return scheme && parsePaint ? Object.freeze(parsePaint(scheme)) : undefined;
  };
  const plot = supportedPlot(area), chart = firstChild(root,'chart');
  if (!area || !plot || !chart) return undefined;
  const styleChoice = pptxChartStyleChoice(root);
  const filterIssue = pptxChartFilterIssue(plot);
  const layout = readManualLayout(area), axes = chartAxes(area,plot);
  const title = firstChild(chart,'title');
  const titleSize = styleChoice?.alternateStyle.source === 'office-2010'
    ? number(attribute(allDescendants(firstChild(title,'tx')).find(node =>
      ['rPr','defRPr'].includes(node.name.localName) && attribute(node,'sz') !== undefined),'sz')) : undefined;
  const legend = firstChild(chart,'legend');
  const smooth = (owner: OoxmlXmlElement) => {
    const flag = plot.name.localName === 'lineChart' && firstChild(owner,'smooth');
    return flag ? boolean(attribute(flag,'val') ?? '1') : undefined;
  };
  const series = pptxChartSeriesNodes(plot).map((element,index) => {
    const labels = firstChild(element,'dLbls');
    const negative = readPptxNegativeFill(element, plot);
    const negativePaint = negative && parsePaint?.(negative);
    const trends = elementChildren(element,'trendline');
    const trend = trends[0], type = valueOf(trend,'trendlineType');
    const errors = firstChild(element,'errBars'), errorType = valueOf(errors,'errValType');
    const annotations: ChartSeriesAnnotations = {};
    if (trend) {
      const trendType = type === 'linear' || type === 'exp' || type === 'movingAvg' ? type : undefined;
      if (trends.length > 1 || !trendType || firstChild(trend,'intercept')
        || number(valueOf(trend,'backward'))) annotations.complexTrend = true;
      else annotations.trend = Object.freeze({ type: trendType, forward:number(valueOf(trend,'forward')) ?? 0,
        period:number(valueOf(trend,'period')) ?? 2, equation:!!boolean(valueOf(trend,'dispEq')) });
    }
    if (errors) {
      const errorKind = errorType === 'stdErr' || errorType === 'stdDev' || errorType === 'percentage' || errorType === 'fixedVal'
        ? errorType : undefined;
      const direction = valueOf(errors, 'errBarType') ?? 'both';
      if (!errorKind || (direction !== 'both' && direction !== 'minus' && direction !== 'plus') || valueOf(errors,'errDir') === 'x') annotations.complexErrors = true;
      else annotations.errors = Object.freeze({type:errorKind, direction,
        value:number(valueOf(errors,'val')) ?? 1 });
    }
    const marker = firstChild(element,'marker');
    const markers = elementChildren(element,'dPt').flatMap(point => {
      const index = number(valueOf(point,'idx')), override = firstChild(point,'marker');
      return override && index !== undefined && Number.isInteger(index) ? [[index, compact({
        symbol:valueOf(override,'symbol'), size:number(valueOf(override,'size')),
      })] as const] : [];
    });
    const paints = elementChildren(element,'dPt').flatMap(point => {
      const index = number(valueOf(point,'idx')), paint = schemePaint(point);
      return paint && index !== undefined && Number.isInteger(index) ? [[index, paint] as const] : [];
    });
    const overrides = elementChildren(element,'dPt').flatMap(point => {
      const index = number(valueOf(point, 'idx')), color = fillColor(point);
      return color && index !== undefined && Number.isInteger(index) ? [[index, color] as const] : [];
    });
    return compact({
      ...annotations, smooth:smooth(element),
      negativePaint:negativePaint?.color ? Object.freeze({ ...negativePaint, color: negativePaint.color }) : undefined,
      fillPaint: schemePaint(element), pointPaints: paints.length ? Object.fromEntries(paints) : undefined,
      fillColor: fillColor(element), pointColors: overrides.length ? Object.fromEntries(overrides) : undefined,
      index: number(valueOf(element,'idx')) ?? index,
      indices: elementChildren(pointCache(element),'pt').map(node => number(attribute(node,'idx')))
        .filter((value): value is number => value !== undefined && Number.isSafeInteger(value) && value >= 0).sort((a,b) => a - b),
      labels: readLabels(labels),
      pointMarkers: markers.length ? Object.fromEntries(markers) : undefined,
      marker: marker && compact({ symbol:valueOf(marker,'symbol'), size:number(valueOf(marker,'size')) }),
      points: elementChildren(labels,'dLbl').map(point => compact({
        index:number(valueOf(point,'idx')), ...readLabels(point), text:firstChild(point,'tx') && readChartTitle(point),
        textEditable: editableChartText(point), layout: readManualLayout(point), numberFormat: readPointNumberFormat(point),
      })),
    });
  });
  const scaling = firstChild(axes.value,'scaling');
  const gridlines = firstChild(axes.value,'minorGridlines');
  const line = firstChild(firstChild(gridlines,'spPr'),'ln');
  const lineColor = attribute(firstChild(firstChild(line,'solidFill'),'srgbClr'),'val');
  const table = firstChild(area,'dTable');
  const hiddenTable = !table && retainedChartTable(area)?.table;
  const tableFlags = (owner: OoxmlXmlElement) => {
    const enabled = (local: string) => Boolean(firstChild(owner,local) && (boolean(valueOf(owner,local)) ?? true));
    return {horizontal:enabled(DATA_TABLE_FLAGS.horizontal), vertical:enabled(DATA_TABLE_FLAGS.vertical),
      outline:enabled(DATA_TABLE_FLAGS.outline), keys:enabled(DATA_TABLE_FLAGS.keys)};
  };
  const hiddenSeries = pptxFilteredSeriesIndices(plot);
  const activeGrid = (axis: OoxmlXmlElement | undefined,local: string) => {
    const node = firstChild(axis,local);
    return node && !firstChild(firstChild(firstChild(node,'spPr'),'ln'),'noFill') ? true : undefined;
  };
  const bars = firstChild(plot,'upDownBars');
  return Object.freeze(compact({
    plot:plot.name.localName === 'barChart' ? 'column' as const : 'line' as const, smooth:smooth(plot),
    valueAxisId: valueOf(axes.value,'axId'),
    ...(axes.value ? { valueAxisHasScaling: Boolean(scaling) } : {}),
    areaColor:fillColor(root),plotColor:fillColor(area),areaPaint:schemePaint(root),plotPaint:schemePaint(area),
    titleOverlay: boolean(valueOf(title,'overlay')) || undefined,
    hideCategory: boolean(valueOf(axes.category,'delete')) || undefined,
    hideValue: boolean(valueOf(axes.value,'delete')) || undefined,
    majorHorizontal: activeGrid(axes.value,'majorGridlines'),
    majorVertical: activeGrid(axes.category,'majorGridlines'),
    minorVertical: activeGrid(axes.category,'minorGridlines'),
    dropLines: firstChild(plot,'dropLines') ? true : undefined,
    hiLowLines: firstChild(plot,'hiLowLines') ? true : undefined,
    barGap: bars ? number(valueOf(bars,'gapWidth')?.replace(/%$/u,'')) ?? 150 : undefined,
    titlePresent: Boolean(title), titleEditable: editableChartText(title), titleLayout: readManualLayout(title),
    layout, style:styleChoice ? styleChoice.style : number(valueOf(root,'style')),
    filterIssue, canAddSeries:!filterIssue && Boolean(pptxSeriesCategories(plot)),
    alternateStyle:styleChoice?.alternateStyle,
    titleTextPoints:titleSize !== undefined && titleSize >= 100 && titleSize <= 400000 ? titleSize / 100 : undefined,
    canFilterSeries: canFilterPptxChartSeries(plot), ...(hiddenSeries.length ? { hiddenSeries } : {}),
    canSetStyle: !styleChoice || !!styleChoice.pair,
    axisTitles: compact({ category: axes.category && readChartTitle(firstChild(axes.category,'title')),
      value: axes.value && readChartTitle(firstChild(axes.value,'title')) }),
    axisTitleTargets: Object.freeze(Object.fromEntries(Object.entries(axes).flatMap(([role, axis]) => {
      const id = valueOf(axis,'axId');
      return id ? [[role, Object.freeze({ id, textEditable: editableChartText(firstChild(axis,'title')) })] as const] : [];
    }))),
    axisTitleLayouts: compact({ category: readManualLayout(firstChild(axes.category,'title')), value: readManualLayout(firstChild(axes.value,'title')) }),
    scale: axes.value && compact({ min:number(valueOf(scaling,'min')), max:number(valueOf(scaling,'max')),
      step:number(valueOf(axes.value,'majorUnit')), logBase:number(valueOf(scaling,'logBase')), minorStep:number(valueOf(axes.value,'minorUnit')) }),
    logScaleAllowed:supportsLogScale(axes.value,plot),
    minorGridlines:gridlines && compact({ color:lineColor, dash:valueOf(line,'prstDash'), hidden:Boolean(firstChild(line,'noFill')) }),
    dataTable:table && tableFlags(table),
    hiddenDataTable:hiddenTable ? tableFlags(hiddenTable) : undefined,
    legend: legend && compact({ position:valueOf(legend,'legendPos') ?? 'r', overlay:Boolean(boolean(valueOf(legend,'overlay'))), layout: readManualLayout(legend) }),
    labels:readLabels(firstChild(plot,'dLbls')), series,
  }));
}
