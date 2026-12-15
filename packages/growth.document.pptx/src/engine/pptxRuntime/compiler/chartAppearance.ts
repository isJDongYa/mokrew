// @ts-nocheck
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { ooxmlElement, ooxmlName, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { PPTX_CHART_DATA_TABLE_FLAGS, PPTX_CHART_LABEL_FLAGS } from '../ast/chartAppearance.js';
import type { PptxChartAppearanceEdit } from '../ast/chartAppearance.js';
import { CHART_DATA_LABEL_XML_FIELDS, chartAxes, readChartTitle, supportedPlot } from '../presentation/chartAppearance.js';
import { isolatedChart } from '../presentation/editorChart.js';
import { editablePptxPlotType, PPTX_SHARED_PLOT_ELEMENTS } from '../presentation/chartTypes.js';
import { pptxChartSeriesNodes, pptxFilteredSeriesIndices, writePptxChartSeriesFilter } from '../presentation/chartSeriesFilter.js';
import { allDescendants, attribute, elementChildren, firstChild, insertBeforeNamedChildren, removeNode,
  setElementText } from '../presentation/editorXmlSupport.js';

const TABLE_FLAGS = { horizontal: 'showHorzBorder', vertical: 'showVertBorder', outline: 'showOutline', keys: 'showKeys' };
const TABLE_ORDER = [...Object.values(TABLE_FLAGS), 'spPr', 'txPr', 'extLst'];
const MARKER_ORDER = ['symbol', 'size', 'spPr', 'extLst'];
const SCALE_ORDER = ['logBase', 'orientation', 'max', 'min', 'extLst'];
const GRID_BEFORE = ['title', 'numFmt', 'majorTickMark', 'minorTickMark', 'tickLblPos', 'spPr', 'txPr', 'crossAx',
  'crosses', 'crossesAt', 'crossBetween', 'majorUnit', 'minorUnit', 'dispUnits', 'extLst'];
const AXIS_TITLE_BEFORE = ['numFmt', 'majorTickMark', 'minorTickMark', 'tickLblPos', 'spPr', 'txPr', 'crossAx', 'extLst'];
const LEGEND_BEFORE = ['plotVisOnly', 'dispBlanksAs', 'showDLblsOverMax', 'extLst'];
const TITLE_LAYOUT_BEFORE = ['overlay', 'spPr', 'txPr', 'extLst'];
const MANUAL_ORDER = ['layoutTarget', 'xMode', 'yMode', 'wMode', 'hMode', 'x', 'y', 'w', 'h', 'extLst'];
const LABEL_ORDER = ['dLbl', 'delete', 'numFmt', 'spPr', 'txPr', 'dLblPos', 'showLegendKey', 'showVal', 'showCatName',
  'showSerName', 'showPercent', 'showBubbleSize', 'separator', 'showLeaderLines', 'leaderLines', 'extLst'];
const LABEL_BEFORE = ['gapWidth', 'overlap', 'dropLines', 'hiLowLines', 'upDownBars', 'marker', 'smooth', 'axId', 'extLst'];
const SERIES_LABEL_BEFORE = ['trendline', 'errBars', 'cat', 'val', 'shape', 'smooth', 'extLst'];

export function writePptxChartAppearance(entries: Map<string, Uint8Array>, edit: PptxChartAppearanceEdit): void {
  const { part, document, plotArea, chartSpace, context } = isolatedChart(entries, edit);
  const plot = supportedPlot(plotArea);
  if (!plot && edit.kind !== 'chartValueScale') throw new Error('PPTX appearance editing requires a single column or line plot');
  const chart = firstChild(chartSpace, 'chart');
  const { prefix, namespaceUri } = chartSpace.name;
  const chartElement = (local, children = []) => ooxmlElement(ooxmlName(prefix, local, namespaceUri), [], children);
  const upsert = (owner, local, value, order) => {
    const found = firstChild(owner, local);
    const element = found ?? chartElement(local);
    setOoxmlAttribute(element, ooxmlName('', 'val', ''), String(value));
    if (!found) insertBeforeNamedChildren(owner, element, order.slice(order.indexOf(local) + 1));
  };
  const ensure = (owner, local, before) => {
    const current = firstChild(owner, local);
    if (current) return current;
    const node = chartElement(local);
    insertBeforeNamedChildren(owner, node, before);
    return node;
  };
  const selectedAxis = (id, role = 'value') => {
    const axis = chartAxes(plotArea, plot)[role];
    if (!axis || attribute(firstChild(axis, 'axId'), 'val') !== id) throw new Error('PPTX chart axis changed before writeback');
    return axis;
  };
  const selectedSeries = id => {
    const matches = pptxChartSeriesNodes(plot).filter((node, position) =>
      Number(attribute(firstChild(node, 'idx'), 'val') ?? position) === id);
    if (matches.length !== 1) throw new Error('PPTX chart series changed before writeback');
    return matches[0];
  };
  const chartText = (owner, text, before) => {
    const old = firstChild(owner, 'tx');
    if (old) {
      const runs = allDescendants(firstChild(old, 'rich')).filter(node => node.name.localName === 't');
      if (runs.length !== 1) throw new Error('PPTX chart title or label has complex or linked text');
      setElementText(runs[0], text);
      return;
    }
    const dml = context.inspection.profile.drawingml;
    const a = (local, children = []) => ooxmlElement(ooxmlName('a', local, dml), [], children);
    const body = chartElement('rich', [a('bodyPr'), a('lstStyle'), a('p', [a('r', [a('t', [{ kind: 'text', value: text }])])])]);
    setOoxmlAttribute(body, ooxmlName('xmlns', 'a', 'http://www.w3.org/2000/xmlns/'), dml);
    insertBeforeNamedChildren(owner, chartElement('tx', [body]), before);
  };
  const unhide = (owner, order) => {
    if (['1', 'true'].includes(attribute(firstChild(owner, 'delete'), 'val'))) upsert(owner, 'delete', '0', order);
  };
  const pointLabel = (seriesIndex, pointIndex) => {
    const series = selectedSeries(seriesIndex);
    const labels = ensure(series, 'dLbls', SERIES_LABEL_BEFORE);
    const found = elementChildren(labels, 'dLbl').find(node => Number(attribute(firstChild(node, 'idx'), 'val')) === pointIndex);
    if (found) return found;
    const point = chartElement('dLbl');
    upsert(point, 'idx', pointIndex, ['idx', 'delete', 'layout', 'tx', ...LABEL_ORDER.slice(2)]);
    insertBeforeNamedChildren(labels, point, LABEL_ORDER.slice(1));
    return point;
  };
  const clearLayout = owner => {
    const layout = firstChild(owner, 'layout');
    const manual = firstChild(layout, 'manualLayout');
    if (!manual) return;
    removeNode(layout, manual);
    if (!elementChildren(layout).length) removeNode(owner, layout);
  };

  switch (edit.kind) {
    case 'chartPlotType': {
      const current = editablePptxPlotType(plotArea);
      if (!current || pptxFilteredSeriesIndices(plot).length) throw new Error('This PPTX chart cannot be safely converted between column and line');
      const bar = edit.chartType === 'bar';
      if (!bar) for (const series of pptxChartSeriesNodes(plot)) {
        for (const flag of elementChildren(series, 'invertIfNegative')) removeNode(series, flag);
      }
      const grouping = chartElement('grouping');
      setOoxmlAttribute(grouping, ooxmlName('', 'val', ''), bar ? 'clustered' : 'standard');
      const direction = chartElement('barDir');
      setOoxmlAttribute(direction, ooxmlName('', 'val', ''), 'col');
      const next = ooxmlElement(ooxmlName(plot.name.prefix, bar ? 'barChart' : 'lineChart', plot.name.namespaceUri),
        [...plot.attributes], [...(bar ? [direction] : []), grouping,
          ...elementChildren(plot).filter(child => PPTX_SHARED_PLOT_ELEMENTS.includes(child.name.localName))]);
      plotArea.children.splice(plotArea.children.indexOf(plot), 1, next);
      break;
    }
    case 'chartLayout': {
      const current = firstChild(plotArea, 'layout');
      const manual = firstChild(current, 'manualLayout');
      if (edit.layout === null) {
        clearLayout(plotArea);
        break;
      }
      const layout = current ?? ensure(plotArea, 'layout', elementChildren(plotArea).map(node => node.name.localName));
      const target = manual ?? ensure(layout, 'manualLayout', ['extLst']);
      const { target: mode, width, height, ...settings } = edit.layout;
      const values = { layoutTarget: mode, ...settings, w: width, h: height };
      for (const [field, value] of Object.entries(values)) upsert(target, field, value, [...Object.keys(values), 'extLst']);
      break;
    }
    case 'chartTitle': {
      const title = firstChild(chart, 'title');
      if (!edit.text) {
        if (title) removeNode(chart, title);
        break;
      }
      chartText(title ?? ensure(chart, 'title', elementChildren(chart).map(node => node.name.localName)),
        edit.text, ['layout', ...TITLE_LAYOUT_BEFORE]);
      break;
    }
    case 'chartSeriesFilter': {
      writePptxChartSeriesFilter(plot, edit.hiddenSeries);
      break;
    }
    case 'chartElementPosition': {
      const { element, position } = edit;
      let target;
      let before = TITLE_LAYOUT_BEFORE;
      switch (element.kind) {
        case 'title': target = firstChild(chart, 'title'); break;
        case 'legend': target = firstChild(chart, 'legend'); break;
        case 'axis-title': target = firstChild(chartAxes(plotArea, plot)[element.axis], 'title'); break;
        case 'label':
          target = pointLabel(element.seriesIndex, element.pointIndex);
          before = ['tx', ...LABEL_ORDER.slice(2)];
          break;
      }
      if (!target) throw new Error('PPTX chart element changed before writeback');
      const manual = ensure(ensure(target, 'layout', before), 'manualLayout', ['extLst']);
      for (const [field, value] of Object.entries({ xMode: 'edge', yMode: 'edge', ...position }))
        upsert(manual, field, value, MANUAL_ORDER);
      break;
    }
    case 'chartElementFill': {
      const series = selectedSeries(edit.seriesIndex);
      const point = edit.pointIndex !== undefined;
      const after = ['dLbls', 'trendline', 'errBars', 'cat', 'val', 'shape', 'smooth', 'extLst'];
      let owner = series;
      if (point) {
        owner = elementChildren(series, 'dPt').find(item => Number(attribute(firstChild(item, 'idx'), 'val')) === edit.pointIndex);
        if (!owner) {
          if (!edit.color) break;
          owner = chartElement('dPt');
          upsert(owner, 'idx', edit.pointIndex, ['idx']);
          insertBeforeNamedChildren(series, owner, after);
        }
      }
      const props = ensure(owner, 'spPr', point ? ['pictureOptions', 'extLst'] : ['invertIfNegative', 'marker', 'pictureOptions', 'dPt', ...after]);
      for (const child of elementChildren(props)) {
        if (['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'].includes(child.name.localName)) removeNode(props, child);
      }
      if (edit.color) {
        const ns = context.inspection.profile.drawingml;
        const rgb = ooxmlElement(ooxmlName('a', 'srgbClr', ns), [{ name: ooxmlName('', 'val', ''), value: edit.color.slice(1) }]);
        const fill = ooxmlElement(ooxmlName('a', 'solidFill', ns), [], [rgb]);
        setOoxmlAttribute(fill, ooxmlName('xmlns', 'a', 'http://www.w3.org/2000/xmlns/'), ns);
        insertBeforeNamedChildren(props, fill, ['ln', 'effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst']);
      } else {
        if (!elementChildren(props).length && !props.attributes.length) removeNode(owner, props);
        if (point && !owner.attributes.length && elementChildren(owner).every(item => item.name.localName === 'idx')) removeNode(series, owner);
      }
      break;
    }
    case 'chartStyle': {
      upsert(chartSpace, 'style', edit.style, ['style', 'clrMapOvr', 'pivotSource', 'protection', 'chart',
        'spPr', 'txPr', 'externalData', 'printSettings', 'userShapes', 'extLst']);
      break;
    }
    case 'chartAxisTitle': {
      const axis = selectedAxis(edit.axisId, edit.axis);
      const current = firstChild(axis, 'title');
      if (edit.text === null) {
        if (current) removeNode(axis, current);
        break;
      }
      chartText(current ?? ensure(axis, 'title', AXIS_TITLE_BEFORE), edit.text, ['layout', 'overlay', 'spPr', 'txPr', 'extLst']);
      break;
    }
    case 'chartLegend': {
      const current = firstChild(chart, 'legend');
      if (edit.position === null) {
        if (current) removeNode(chart, current);
        break;
      }
      const legend = current ?? ensure(chart, 'legend', LEGEND_BEFORE);
      const order = ['legendPos', 'legendEntry', 'layout', 'overlay', 'spPr', 'txPr', 'extLst'];
      upsert(legend, 'legendPos', edit.position, order);
      clearLayout(legend);
      if (!current) upsert(legend, 'overlay', '0', order);
      break;
    }
    case 'chartLabels': {
      const labels = edit.seriesIndex === undefined ? ensure(plot, 'dLbls', LABEL_BEFORE)
        : ensure(selectedSeries(edit.seriesIndex), 'dLbls', SERIES_LABEL_BEFORE);
      const { position, showValue, showSeries, showCategory, separator } = edit.labels;
      unhide(labels, LABEL_ORDER);
      upsert(labels, 'dLblPos', position, LABEL_ORDER);
      for (const [field, value] of Object.entries({ showValue, showSeries, showCategory })) {
        upsert(labels, CHART_DATA_LABEL_XML_FIELDS[field], value ? '1' : '0', LABEL_ORDER);
      }
      setElementText(ensure(labels, 'separator', LABEL_ORDER.slice(LABEL_ORDER.indexOf('separator') + 1)), separator);
      break;
    }
    case 'chartPointLabel': {
      const point = pointLabel(edit.seriesIndex, edit.pointIndex);
      const current = firstChild(point, 'tx');
      if (!current || readChartTitle(point) !== edit.text) {
        chartText(point, edit.text, LABEL_ORDER.slice(2));
      }
      const order = ['idx', 'delete', 'layout', 'tx', ...LABEL_ORDER.slice(2)];
      unhide(point, order);
      upsert(point, 'dLblPos', edit.position, order);
      for (const field of PPTX_CHART_LABEL_FLAGS) upsert(point, CHART_DATA_LABEL_XML_FIELDS[field], '0', order);
      break;
    }
    case 'chartSeriesMarker': {
      if (plot.name.localName !== 'lineChart') throw new Error('PPTX marker editing requires a line series');
      const series = selectedSeries(edit.seriesIndex);
      const current = firstChild(series, 'marker');
      const marker = current ?? chartElement('marker');
      upsert(marker, 'symbol', edit.marker.symbol, MARKER_ORDER);
      upsert(marker, 'size', edit.marker.size, MARKER_ORDER);
      if (!current) insertBeforeNamedChildren(series, marker, ['dPt', 'dLbls', 'trendline', 'errBars', 'cat', 'val', 'smooth', 'extLst']);
      break;
    }
    case 'chartValueScale': {
      const axes = elementChildren(plotArea,'valAx').filter(axis=>attribute(firstChild(axis,'axId'),'val')===edit.axisId);
      const associated = elementChildren(plotArea).some(item=>/Chart$/u.test(item.name.localName)
        && elementChildren(item,'axId').some(id=>attribute(id,'val')===edit.axisId));
      if (axes.length !== 1 || !associated) throw new Error('PPTX value axis changed before writeback');
      const axis = axes[0];
      const scaling = firstChild(axis, 'scaling');
      if (!scaling) throw new Error('PPTX value axis scaling was not found');
      for (const [key,field] of [['minimum','min'],['maximum','max'],['majorUnit','majorUnit'],['minorUnit','minorUnit']]) {
        const value = edit.bounds?.[key];
        if (value === undefined) continue;
        const owner = key.endsWith('Unit') ? axis : scaling;
        if (value !== null) upsert(owner,field,value,owner===axis ? GRID_BEFORE : SCALE_ORDER);
        else if (firstChild(owner,field)) removeNode(owner,firstChild(owner,field));
      }
      const current = firstChild(scaling, 'logBase');
      if (edit.base !== null) upsert(scaling, 'logBase', edit.base, SCALE_ORDER);
      else if (current) removeNode(scaling, current);
      break;
    }
    case 'chartMinorGridlines': {
      const axis = selectedAxis(edit.axisId);
      const current = firstChild(axis, 'minorGridlines');
      if (!edit.gridlines) {
        if (current) removeNode(axis, current);
        break;
      }
      if (current) {
        const line = firstChild(firstChild(current, 'spPr'), 'ln');
        const noFill = firstChild(line, 'noFill');
        if (noFill) removeNode(line, noFill);
      } else {
        const dml = context.inspection.profile.drawingml;
        const val = (local, value) => ({ name: ooxmlName('', local, ''), value: String(value) });
        const a = (local, children = [], attrs = []) => ooxmlElement(ooxmlName('a', local, dml), attrs, children);
        const { color, dash } = edit.gridlines;
        const line = a('ln', [a('solidFill', [a('srgbClr', [], [val('val', color)])]),
          a('prstDash', [], [val('val', dash)])], [val('w', 7620)]);
        const style = chartElement('spPr', [line]);
        setOoxmlAttribute(style, ooxmlName('xmlns', 'a', 'http://www.w3.org/2000/xmlns/'), dml);
        insertBeforeNamedChildren(axis, chartElement('minorGridlines', [style]), GRID_BEFORE);
      }
      break;
    }
    case 'chartDataTable': {
      const current = firstChild(plotArea, 'dTable');
      if (edit.flags === null) {
        if (current) removeNode(plotArea, current);
        break;
      }
      const table = current ?? chartElement('dTable');
      for (const field of PPTX_CHART_DATA_TABLE_FLAGS) {
        if (edit.flags[field] !== undefined) upsert(table, TABLE_FLAGS[field], edit.flags[field] ? '1' : '0', TABLE_ORDER);
      }
      if (!current) insertBeforeNamedChildren(plotArea, table, ['spPr', 'extLst']);
      break;
    }
  }
  writeArchiveText(entries, part, serializeOoxmlXml(document));
}
