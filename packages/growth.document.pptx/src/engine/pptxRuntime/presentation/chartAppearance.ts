// @ts-nocheck
import { allDescendants, attribute, elementChildren, elementText, firstChild } from './editorXmlSupport.js';

import { pptxSeriesCategories } from './chartTypes.js';

export const CHART_DATA_LABEL_XML_FIELDS = { showValue:'showVal',showCategory:'showCatName',showSeries:'showSerName',showLegend:'showLegendKey',
  showPercent:'showPercent',showBubble:'showBubbleSize' };
const DATA_TABLE_FLAGS = { horizontal:'showHorzBorder', vertical:'showVertBorder', outline:'showOutline', keys:'showKeys' };
const valueOf = (node, child) => attribute(firstChild(node, child), 'val');
const boolean = value => value == null ? undefined : value === '1' || value === 'true';
const number = value => value != null && Number.isFinite(Number(value)) ? Number(value) : undefined;
const compact = object => Object.fromEntries(Object.entries(object).filter(([,value]) => value !== undefined));
const plots = plotArea => elementChildren(plotArea).filter(({ name }) => /Chart$/u.test(name.localName));

export function supportedPlot(area) {
  const match = plots(area);
  if (match.length !== 1) return undefined;
  const [plot] = match;
  return plot.name.localName === 'lineChart' || (plot.name.localName === 'barChart' && valueOf(plot,'barDir') === 'col') ? plot : undefined;
}

export function chartAxes(area, plot) {
  if (!plot) return {};
  const ids = new Set(elementChildren(plot,'axId').map(child => attribute(child,'val')));
  const nodes = elementChildren(area).filter(node => ids.has(valueOf(node,'axId')));
  return {
    category: nodes.find(node => ['catAx','dateAx'].includes(node.name.localName)),
    value: nodes.find(node => node.name.localName === 'valAx'),
  };
}

export function readChartTitle(node) {
  const source = firstChild(node,'tx');
  const paragraphs = elementChildren(firstChild(source,'rich'),'p');
  if (paragraphs.length) return paragraphs.map(paragraph => allDescendants(paragraph)
    .filter(item => item.name.localName === 't').map(elementText).join('')).join('\n');
  return allDescendants(source).filter(item => item.name.localName === 'v').map(elementText).join(' ');
}

export function editableChartText(node) {
  const text = firstChild(node, 'tx');
  return !text || allDescendants(firstChild(text, 'rich')).filter(item => item.name.localName === 't').length === 1;
}

function readLabels(node) {
  if (!node) return undefined;
  const value = Object.fromEntries(Object.entries(CHART_DATA_LABEL_XML_FIELDS).map(([field,local]) => [field,boolean(valueOf(node,local))]));
  const separator = firstChild(node,'separator');
  return compact({ ...value, hidden: boolean(valueOf(node,'delete')), position: valueOf(node,'dLblPos'),
    separator: separator && elementText(separator) });
}

function pointCache(series) {
  const values = firstChild(series,'val');
  const source = firstChild(values,'numRef') ?? firstChild(values,'numLit');
  return firstChild(source,'numCache') ?? source;
}

function supportsLogScale(axis, plot) {
  if (!axis) return false;
  const scaling = firstChild(axis,'scaling');
  const min = valueOf(scaling,'min'), max = valueOf(scaling,'max');
  const points = elementChildren(plot,'ser').map(series => elementChildren(pointCache(series),'pt'));
  const positive = value => String(value).trim() !== '' && Number.isFinite(Number(value)) && Number(value) > 0;
  return points.length > 0 && [min,max].every(value => value === undefined || positive(value))
    && (min === undefined || max === undefined || Number(min) < Number(max))
    && points.every(series => series.length > 0 && series.every(point => positive(elementText(firstChild(point,'v')))));
}

export function readPptxChartAppearance(root, area) {
  const plot = supportedPlot(area), chart = firstChild(root,'chart');
  if (!plot || !chart) return undefined;
  const manual = firstChild(firstChild(area,'layout'),'manualLayout'), axes = chartAxes(area,plot);
  const layout = manual && compact({
    target: valueOf(manual,'layoutTarget'), xMode:valueOf(manual,'xMode'), yMode:valueOf(manual,'yMode'),
    wMode:valueOf(manual,'wMode'), hMode:valueOf(manual,'hMode'), x:number(valueOf(manual,'x')),
    y:number(valueOf(manual,'y')), width:number(valueOf(manual,'w')), height:number(valueOf(manual,'h')),
  });
  const legend = firstChild(chart,'legend');
  const series = elementChildren(plot,'ser').map((element,index) => {
    const labels = firstChild(element,'dLbls');
    const marker = firstChild(element,'marker');
    return compact({
      index: number(valueOf(element,'idx')) ?? index,
      indices: elementChildren(pointCache(element),'pt').map(node => number(attribute(node,'idx')))
        .filter(value => Number.isSafeInteger(value) && value >= 0).sort((a,b) => a-b),
      labels: readLabels(labels),
      marker: marker && compact({ symbol:valueOf(marker,'symbol'), size:number(valueOf(marker,'size')) }),
      points: elementChildren(labels,'dLbl').map(point => compact({
        index:number(valueOf(point,'idx')), ...readLabels(point), text:firstChild(point,'tx') && readChartTitle(point),
        textEditable: editableChartText(point),
      })),
    });
  });
  const scaling = firstChild(axes.value,'scaling');
  const gridlines = firstChild(axes.value,'minorGridlines');
  const line = firstChild(firstChild(gridlines,'spPr'),'ln');
  const lineColor = attribute(firstChild(firstChild(line,'solidFill'),'srgbClr'),'val');
  const table = firstChild(area,'dTable');
  return Object.freeze(compact({
    plot:plot.name.localName === 'barChart' ? 'column' : 'line',
    valueAxisId: valueOf(axes.value,'axId'),
    ...(axes.value ? { valueAxisHasScaling: Boolean(scaling) } : {}),
    layout, style:number(valueOf(root,'style')), canAddSeries:Boolean(pptxSeriesCategories(plot)),
    canSetStyle: !elementChildren(root).some(child => child.name.localName === 'AlternateContent'
      && allDescendants(child).some(item => item.name.localName === 'style')),
    axisTitles: compact({ category: axes.category && readChartTitle(firstChild(axes.category,'title')),
      value: axes.value && readChartTitle(firstChild(axes.value,'title')) }),
    axisTitleTargets: Object.freeze(Object.fromEntries(Object.entries(axes).flatMap(([role, axis]) => {
      const id = valueOf(axis,'axId');
      return id ? [[role, Object.freeze({ id, textEditable: editableChartText(firstChild(axis,'title')) })]] : [];
    }))),
    scale: axes.value && compact({ min:number(valueOf(scaling,'min')), max:number(valueOf(scaling,'max')),
      step:number(valueOf(axes.value,'majorUnit')), logBase:number(valueOf(scaling,'logBase')), minorStep:number(valueOf(axes.value,'minorUnit')) }),
    logScaleAllowed:supportsLogScale(axes.value,plot),
    minorGridlines:gridlines && compact({ color:lineColor, dash:valueOf(line,'prstDash'), hidden:Boolean(firstChild(line,'noFill')) }),
    dataTable:table && Object.fromEntries(Object.entries(DATA_TABLE_FLAGS).map(([field,local]) =>
      [field,Boolean(firstChild(table,local) && (boolean(valueOf(table,local)) ?? true))])),
    legend: legend && { position:valueOf(legend,'legendPos') ?? 'r', overlay:Boolean(boolean(valueOf(legend,'overlay'))) },
    labels:readLabels(firstChild(plot,'dLbls')), series,
  }));
}
