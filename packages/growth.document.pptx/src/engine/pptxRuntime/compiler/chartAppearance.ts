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
import type { OoxmlXmlAttribute, OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { cloneOoxmlNode, ooxmlElement, ooxmlName, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { PPTX_CHART_DATA_TABLE_FLAGS, PPTX_CHART_LABEL_FLAGS } from '../ast/chartAppearance.js';
import type { PptxChartAppearanceEdit } from '../ast/chartAppearance.js';
import { CHART_DATA_LABEL_XML_FIELDS, chartTableExtension, retainedChartTable, chartAxes, readChartTitle, supportedPlot } from '../presentation/chartAppearance.js';
import { isolatedChart } from '../presentation/editorChart.js';
import { pptxChartStyleChoice } from '../presentation/chartStyleChoice.js';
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
  const candidates = edit.kind === 'chartSeriesFilter'
    ? elementChildren(plotArea).filter(item => /Chart$/u.test(item.name.localName)) : [];
  const plot = candidates.length === 1 ? candidates[0] : supportedPlot(plotArea);
  if (!plot && edit.kind !== 'chartAxisTitle' && edit.kind !== 'chartValueScale' && edit.kind !== 'chartAxisIdRepair') throw new Error('PPTX appearance editing requires a single column or line plot');
  const chart = firstChild(chartSpace, 'chart');
  const { prefix, namespaceUri } = chartSpace.name;
  const chartElement = (local: string, children: OoxmlXmlNode[] = []) => ooxmlElement(ooxmlName(prefix, local, namespaceUri), [], children);
  const upsert = (owner: OoxmlXmlElement | undefined, local: string | undefined, value: unknown, order: string[]) => {
    if (!owner || !local) throw new Error('PPTX chart setting target is missing');
    const found = firstChild(owner, local);
    const element = found ?? chartElement(local);
    setOoxmlAttribute(element, ooxmlName('', 'val', ''), String(value));
    if (!found) insertBeforeNamedChildren(owner, element, order.slice(order.indexOf(local) + 1));
  };
  const ensure = (owner: OoxmlXmlElement | undefined, local: string, before: string[]) => {
    if (!owner) throw new Error('PPTX chart setting target is missing');
    const current = firstChild(owner, local);
    if (current) return current;
    const node = chartElement(local);
    insertBeforeNamedChildren(owner, node, before);
    return node;
  };
  const selectedAxis = (id: string, role: 'value' | 'category' = 'value') => {
    const axis = chartAxes(plotArea, plot)[role];
    if (!axis || attribute(firstChild(axis, 'axId'), 'val') !== id) throw new Error('PPTX chart axis changed before writeback');
    return axis;
  };
  const selectedSeries = (id: number) => {
    const matches = pptxChartSeriesNodes(plot).filter((node, position) =>
      Number(attribute(firstChild(node, 'idx'), 'val') ?? position) === id);
    if (!matches[0] || matches.length !== 1) throw new Error('PPTX chart series changed before writeback');
    return matches[0];
  };
  const chartText = (owner: OoxmlXmlElement, text: string, before: string[]) => {
    const old = firstChild(owner, 'tx');
    if (old) {
      const runs = allDescendants(firstChild(old, 'rich')).filter(node => node.name.localName === 't');
      if (runs.length !== 1) throw new Error('PPTX chart title or label has complex or linked text');
      setElementText(itemAt(runs, 0), text);
      return;
    }
    const dml = context.inspection.profile.drawingml;
    const a = (local: string, children: OoxmlXmlNode[] = []) => ooxmlElement(ooxmlName('a', local, dml), [], children);
    const body = chartElement('rich', [a('bodyPr'), a('lstStyle'), a('p', [a('r', [a('t', [{ kind: 'text', value: text }])])])]);
    setOoxmlAttribute(body, ooxmlName('xmlns', 'a', 'http://www.w3.org/2000/xmlns/'), dml);
    insertBeforeNamedChildren(owner, chartElement('tx', [body]), before);
  };
  const unhide = (owner: OoxmlXmlElement) => {
    // The delete marker and the label settings are alternatives in DrawingML.
    const hidden = firstChild(owner, 'delete');
    if (hidden) removeNode(owner, hidden);
  };
  const pointLabel = (seriesIndex: number, pointIndex: number) => {
    const series = selectedSeries(seriesIndex);
    const labels = ensure(series, 'dLbls', SERIES_LABEL_BEFORE);
    const found = elementChildren(labels, 'dLbl').find(node => Number(attribute(firstChild(node, 'idx'), 'val')) === pointIndex);
    if (found) return found;
    const point = chartElement('dLbl');
    upsert(point, 'idx', pointIndex, ['idx', 'delete', 'layout', 'tx', ...LABEL_ORDER.slice(2)]);
    insertBeforeNamedChildren(labels, point, LABEL_ORDER.slice(1));
    return point;
  };
  const clearLayout = (owner: OoxmlXmlElement | undefined) => {
    const layout = firstChild(owner, 'layout');
    const manual = firstChild(layout, 'manualLayout');
    if (!manual) return;
    removeNode(layout, manual);
    if (!elementChildren(layout).length) removeNode(owner, layout);
  };

  switch (edit.kind) {
    case 'chartAxisIdRepair': {
      const replacements = new Map(edit.mapping.map(({from, to}) => [from, to]));
      const remaining = new Set(replacements.keys());
      for (const owner of elementChildren(plotArea)) {
        if (owner.name.namespaceUri !== namespaceUri) continue;
        const axis = ['valAx', 'catAx', 'dateAx', 'serAx'].includes(owner.name.localName);
        if (!axis && !owner.name.localName.endsWith('Chart')) continue;
        for (const node of elementChildren(owner)) {
          if (node.name.namespaceUri !== namespaceUri || !(node.name.localName === 'axId'
            || axis && node.name.localName === 'crossAx')) continue;
          const before = attribute(node, 'val');
          if (!before || !replacements.has(before)) continue;
          setOoxmlAttribute(node, ooxmlName('', 'val', ''), replacements.get(before));
          remaining.delete(before);
        }
      }
      if (remaining.size) throw new Error('PPTX chart axis repair target has changed');
      break;
    }
    case 'chartPlotType': {
      const current = editablePptxPlotType(plotArea);
      if (!plotArea || !plot || !current || pptxFilteredSeriesIndices(plot).length) throw new Error('This PPTX chart cannot be safely converted between column and line');
      const target = edit.chartType;
      const bar = ['bar','horizontal','combo'].includes(target);
      const xy = target === 'bubble' || target === 'scatter';
      const val = (name: string,value: string) => {
        const item = chartElement(name);
        setOoxmlAttribute(item,ooxmlName('','val',''),value);
        return item;
      };
      const nodes = pptxChartSeriesNodes(plot);
      const axes = chartAxes(plotArea, plot);
      const axisIds = elementChildren(plot,'axId');
      const kind = bar ? 'barChart' : target + 'Chart';
      const children: OoxmlXmlElement[] = [];
      if (bar) children.push(val('barDir',target === 'horizontal' ? 'bar' : 'col'));
      if (bar || target === 'line' || target === 'area') children.push(val('grouping',bar ? 'clustered' : 'standard'));
      if (target === 'radar') children.push(val('radarStyle','standard'));
      if (target === 'scatter') children.push(val('scatterStyle','marker'));
      if (target === 'pie') children.push(val('varyColors','1'));
      for (const [index,series] of nodes.entries()) {
        if (!bar || target === 'combo' && index > 0) {
          for (const flag of elementChildren(series,'invertIfNegative')) removeNode(series,flag);
        }
        if (!xy || index > 0 && target === 'bubble') continue;
        const x = firstChild(series,'cat'), y = firstChild(series,'val');
        if (!x || !y) throw new Error('PPTX chart series is missing its categories or values');
        const replacement = [chartElement('xVal',x.children),chartElement('yVal',y.children)];
        if (target === 'bubble') {
          const size = firstChild(nodes[1], 'val');
          if (!size) throw new Error('PPTX bubble chart requires a second value series');
          replacement.push(chartElement('bubbleSize', size.children));
        }
        removeNode(series,x);
        removeNode(series,y);
        for (const item of replacement) insertBeforeNamedChildren(series,item,['extLst']);
      }
      if (target === 'horizontal') {
        upsert(axes.category,'axPos','l',['axPos','majorGridlines','minorGridlines',...GRID_BEFORE]);
        upsert(axes.value,'axPos','b',['axPos','majorGridlines','minorGridlines',...GRID_BEFORE]);
      }
      if (target === 'pie') {
        removeNode(plotArea,axes.category);
        removeNode(plotArea,axes.value);
      }
      if (xy) {
        // Value axes have no category-specific tick alignment, label skips,
        // or calendar units. Preserve the author's common axis properties.
        const incompatible = new Set(['auto','lblAlgn','lblOffset','tickLblSkip','tickMarkSkip','noMultiLvlLbl',
          'baseTimeUnit','majorTimeUnit','minorTimeUnit']);
        if (!axes.category) throw new Error('PPTX chart has no category axis');
        const horizontal = ooxmlElement(ooxmlName(prefix,'valAx',namespaceUri),[...axes.category.attributes],
          elementChildren(axes.category).filter(node => !incompatible.has(node.name.localName)));
        plotArea.children.splice(plotArea.children.indexOf(axes.category),1,horizontal);
      }
      for (const child of elementChildren(plot)) {
        const name = child.name.localName;
        if (!PPTX_SHARED_PLOT_ELEMENTS.includes(name)) continue;
        if (target === 'pie' && (name === 'axId' || name === 'varyColors')) continue;
        if (name === 'ser' && (target === 'combo' || target === 'bubble') && child !== nodes[0]) continue;
        if (target === 'stock' && name === 'varyColors') continue;
        if (target === 'stock' && child === axisIds[0]) children.push(chartElement('hiLowLines'));
        children.push(child);
      }
      const replacement = [ooxmlElement(ooxmlName(plot.name.prefix,kind,plot.name.namespaceUri),[...plot.attributes],children)];
      if (target === 'combo') replacement.push(chartElement('lineChart',[
        val('grouping','standard'),...nodes.slice(1),...axisIds.map(axis => cloneOoxmlNode(axis)),
      ]));
      plotArea.children.splice(plotArea.children.indexOf(plot),1,...replacement);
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
    case 'chartAdornment': {
      const setting = edit.setting;
      const remove = (owner: OoxmlXmlElement | undefined,name: string) => {
        const entry = firstChild(owner,name);
        if (entry) removeNode(owner,entry);
      };
      const lineOrder = ['dropLines','hiLowLines','upDownBars','marker','smooth','axId','extLst'];
      if (setting.element === 'axis') {
        const axis = chartAxes(plotArea,plot)[setting.axis];
        upsert(axis,'delete',setting.visible ? '0':'1',['delete','axPos','majorGridlines','minorGridlines',...GRID_BEFORE]);
      } else if (setting.element === 'grid') {
        const axis = chartAxes(plotArea,plot)[setting.grid==='majorHorizontal'?'value':'category'];
        const name = setting.grid==='minorVertical'?'minorGridlines':'majorGridlines';
        if (setting.visible) {
          const grid = ensure(axis,name,name==='majorGridlines'?['minorGridlines',...GRID_BEFORE]:GRID_BEFORE);
          const line = firstChild(firstChild(grid,'spPr'),'ln');
          if (line) remove(line,'noFill');
        } else remove(axis,name);
      } else if (setting.element === 'lines') {
        for (const name of ['dropLines','hiLowLines']) {
          if (setting.lines===name) ensure(plot,name,lineOrder.slice(lineOrder.indexOf(name)+1));
          else remove(plot,name);
        }
      } else if (setting.element === 'bars') {
        if (setting.gap===null) remove(plot,'upDownBars');
        else {
          const bars = ensure(plot,'upDownBars',lineOrder.slice(3));
          const value = context.inspection.profile.conformance==='strict'?setting.gap+'%':setting.gap;
          upsert(bars,'gapWidth',value,['gapWidth','upBars','downBars','extLst']);
          ensure(bars,'upBars',['downBars','extLst']);
          ensure(bars,'downBars',['extLst']);
        }
      } else if (setting.element === 'trend') {
        const series = selectedSeries(setting.seriesIndex);
        const trend = setting.trend;
        if (!trend) remove(series,'trendline');
        else {
          const line = ensure(series,'trendline',['errBars','cat','val','shape','smooth','extLst']);
          const order = ['trendlineType','order','period','forward','backward','intercept','dispRSqr','dispEq','trendlineLbl','extLst'];
          upsert(line,'trendlineType',trend.type,order);
          if (trend.type==='movingAvg') upsert(line,'period',trend.period,order);
          else remove(line,'period');
          if (trend.forward) upsert(line,'forward',trend.forward,order);
          else remove(line,'forward');
          upsert(line,'dispEq',trend.equation?'1':'0',order);
        }
      } else if (setting.element === 'errors') {
        const series = selectedSeries(setting.seriesIndex);
        const errors = setting.errors;
        if (!errors) remove(series,'errBars');
        else {
          const bars = ensure(series,'errBars',['cat','val','shape','smooth','extLst']);
          const order = ['errDir','errBarType','errValType','noEndCap','plus','minus','val','spPr','extLst'];
          upsert(bars,'errDir','y',order);
          upsert(bars,'errBarType',errors.direction,order);
          upsert(bars,'errValType',errors.type,order);
          if (errors.type==='stdErr') remove(bars,'val');
          else upsert(bars,'val',errors.value,order);
        }
      }
      break;
    }
    case 'chartTitle': {
      const title = firstChild(chart, 'title');
      if (!edit.text) {
        if (title) removeNode(chart, title);
        break;
      }
      const current = title ?? ensure(chart,'title',elementChildren(chart).map(node=>node.name.localName));
      const oldText = firstChild(current,'tx');
      if (edit.replaceTitle && oldText) removeNode(current,oldText);
      chartText(current,edit.text,['layout',...TITLE_LAYOUT_BEFORE]);
      if (edit.overlay !== undefined) {
        clearLayout(current);
        upsert(current,'overlay',edit.overlay?'1':'0',TITLE_LAYOUT_BEFORE);
      }
      break;
    }
    case 'chartSeriesFilter': {
      writePptxChartSeriesFilter(plot, edit.hiddenSeries);
      break;
    }
    case 'chartElementPosition': {
      const { element, position } = edit;
      let target: OoxmlXmlElement | undefined;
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
      if (position === null) {
        clearLayout(target);
        break;
      }
      const manual = ensure(ensure(target, 'layout', before), 'manualLayout', ['extLst']);
      for (const [field, value] of Object.entries({ xMode: 'edge', yMode: 'edge', ...position }))
        upsert(manual, field, value, MANUAL_ORDER);
      break;
    }
    case 'chartElementFill': {
      const area = 'area' in edit ? edit.area : undefined;
      const series = 'seriesIndex' in edit ? selectedSeries(edit.seriesIndex) : area === 'area' ? chartSpace : plotArea;
      if (!series) throw new Error('PPTX chart color target is missing');
      const pointIndex = 'pointIndex' in edit ? edit.pointIndex : undefined;
      const point = pointIndex !== undefined;
      const after = ['dLbls', 'trendline', 'errBars', 'cat', 'val', 'shape', 'smooth', 'extLst'];
      let owner: OoxmlXmlElement | undefined = series;
      if (point) {
        owner = elementChildren(series, 'dPt').find(item => Number(attribute(firstChild(item, 'idx'), 'val')) === pointIndex);
        if (!owner) {
          if (!edit.color && !edit.scheme) break;
          owner = chartElement('dPt');
          upsert(owner, 'idx', pointIndex, ['idx']);
          insertBeforeNamedChildren(series, owner, after);
        }
      }
      const props = ensure(owner, 'spPr', area==='area'?['txPr','externalData','printSettings','userShapes','extLst']
        :area==='plot'?['extLst']:point ? ['pictureOptions', 'extLst'] : ['invertIfNegative', 'marker', 'pictureOptions', 'dPt', ...after]);
      for (const child of elementChildren(props)) {
        if (['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'].includes(child.name.localName)) removeNode(props, child);
      }
      const colorValue = edit.scheme ?? edit.color?.slice(1);
      if (colorValue) {
        const ns = context.inspection.profile.drawingml;
        const color = ooxmlElement(ooxmlName('a', edit.scheme ? 'schemeClr' : 'srgbClr', ns),
          [{ name: ooxmlName('', 'val', ''), value: colorValue }]);
        const fill = ooxmlElement(ooxmlName('a', 'solidFill', ns), [], [color]);
        setOoxmlAttribute(fill, ooxmlName('xmlns', 'a', 'http://www.w3.org/2000/xmlns/'), ns);
        insertBeforeNamedChildren(props, fill, ['ln', 'effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst']);
      } else {
        if (!elementChildren(props).length && !props.attributes.length) removeNode(owner, props);
        if (point && !owner.attributes.length && elementChildren(owner).every(item => item.name.localName === 'idx')) removeNode(series, owner);
      }
      break;
    }
    case 'chartStyle': {
      const choice = pptxChartStyleChoice(chartSpace);
      if (choice || edit.primary !== undefined) {
        if (!choice?.pair || edit.primary !== edit.style + 100) throw new Error('PPTX chart style carrier changed before writeback');
        setOoxmlAttribute(choice.pair.primary, ooxmlName('', 'val', ''), String(edit.primary));
        setOoxmlAttribute(choice.pair.fallback, ooxmlName('', 'val', ''), String(edit.style));
        break;
      }
      upsert(chartSpace, 'style', edit.style, ['style', 'clrMapOvr', 'pivotSource', 'protection', 'chart',
        'spPr', 'txPr', 'externalData', 'printSettings', 'userShapes', 'extLst']);
      break;
    }
    case 'chartAxisTitle': {
      const choices = elementChildren(plotArea).filter(node => (edit.axis === 'value'
        ? node.name.localName === 'valAx' : ['catAx','dateAx'].includes(node.name.localName))
        && attribute(firstChild(node, 'axId'), 'val') === edit.axisId);
      if (choices.length !== 1) throw new Error('PPTX chart axis changed before writeback');
      const axis = choices[0];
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
      const targets = edit.series.map(index => ensure(selectedSeries(index), 'dLbls', SERIES_LABEL_BEFORE));
      if (edit.plot) targets.push(ensure(plot, 'dLbls', LABEL_BEFORE));
      const { position, showValue, showSeries, showCategory, separator } = edit.labels;
      for (const labels of targets) {
        unhide(labels);
        upsert(labels, 'dLblPos', position, LABEL_ORDER);
        const settings = { showValue, showSeries, showCategory };
        for (const field of ['showValue', 'showSeries', 'showCategory'] as const) {
          const value = settings[field];
          upsert(labels, CHART_DATA_LABEL_XML_FIELDS[field], value ? '1' : '0', LABEL_ORDER);
        }
        for (const [field, value] of Object.entries(edit.defaults)) {
          if (field !== 'showLegend' && field !== 'showPercent' && field !== 'showBubble') continue;
          const tag = CHART_DATA_LABEL_XML_FIELDS[field];
          if (!firstChild(labels, tag)) upsert(labels, tag, value ? '1' : '0', LABEL_ORDER);
        }
        setElementText(ensure(labels, 'separator', LABEL_ORDER.slice(LABEL_ORDER.indexOf('separator') + 1)), separator);
      }
      break;
    }
    case 'chartPointNumberFormat': {
      const point = pointLabel(edit.seriesIndex, edit.pointIndex);
      const order = ['idx', 'delete', 'layout', 'tx', ...LABEL_ORDER.slice(2)];
      const format = ensure(point, 'numFmt', order.slice(order.indexOf('numFmt') + 1));
      setOoxmlAttribute(format, ooxmlName('', 'formatCode', ''), edit.format);
      setOoxmlAttribute(format, ooxmlName('', 'sourceLinked', ''), '0');
      upsert(point, 'showVal', '1', order);
      break;
    }
    case 'chartPointLabel': {
      const point = pointLabel(edit.seriesIndex, edit.pointIndex);
      if (edit.overrideDefault || edit.disableRange) {
        const list = ensure(point,'extLst',[]);
        const uri = '{CE6537A1-D6FC-4F65-9D91-7224C49458BB}';
        const ns = 'http://schemas.microsoft.com/office/drawing/2012/chart';
        const clear = (key: string) => {
          const matches = elementChildren(list,'ext').filter(ext => ext.name.namespaceUri === namespaceUri
            && attribute(ext,'uri')?.toUpperCase() === uri).flatMap(ext =>
              elementChildren(ext,key).filter(item => item.name.namespaceUri === ns));
          if (!matches.length) {
            const flag = ooxmlElement(ooxmlName('c15',key,ns), [], []);
            setOoxmlAttribute(flag,ooxmlName('xmlns','c15','http://www.w3.org/2000/xmlns/'),ns);
            const ext = chartElement('ext',[flag]);
            setOoxmlAttribute(ext,ooxmlName('','uri',''),uri);
            list.children.push(ext);
            matches.push(flag);
          }
          for (const flag of matches) setOoxmlAttribute(flag,ooxmlName('','val',''),'0');
        };
        if (edit.overrideDefault) clear('xForSave');
        if (edit.disableRange) clear('showDataLabelsRange');
      }
      const current = firstChild(point, 'tx');
      if (!current || readChartTitle(point) !== edit.text) {
        chartText(point, edit.text, LABEL_ORDER.slice(2));
      }
      const order = ['idx', 'delete', 'layout', 'tx', ...LABEL_ORDER.slice(2)];
      unhide(point);
      upsert(point, 'dLblPos', edit.position, order);
      for (const field of PPTX_CHART_LABEL_FLAGS) upsert(point, CHART_DATA_LABEL_XML_FIELDS[field], '0', order);
      break;
    }
    case 'chartSeriesMarker': {
      if (plot?.name.localName !== 'lineChart') throw new Error('PPTX marker editing requires a line series');
      const series = selectedSeries(edit.seriesIndex);
      let owner = series;
      if (edit.pointIndex !== undefined) {
        const matches = elementChildren(series, 'dPt').filter(item =>
          Number(attribute(firstChild(item, 'idx'), 'val')) === edit.pointIndex);
        if (matches.length > 1) throw new Error('PPTX chart point has duplicate overrides');
        owner = matches[0] ?? chartElement('dPt');
        if (!matches.length) {
          upsert(owner, 'idx', edit.pointIndex, ['idx']);
          insertBeforeNamedChildren(series, owner, ['dLbls', ...SERIES_LABEL_BEFORE]);
        }
      }
      const current = firstChild(owner, 'marker');
      const marker = current ?? chartElement('marker');
      upsert(marker, 'symbol', edit.marker.symbol, MARKER_ORDER);
      upsert(marker, 'size', edit.marker.size, MARKER_ORDER);
      if (!current) insertBeforeNamedChildren(owner, marker, owner !== series
        ? ['bubble3D', 'explosion', 'spPr', 'pictureOptions', 'extLst'] : ['dPt', 'dLbls', 'trendline', 'errBars', 'cat', 'val', 'smooth', 'extLst']);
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
      for (const [key,field] of [['minimum','min'],['maximum','max'],['majorUnit','majorUnit'],['minorUnit','minorUnit']] as const) {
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
        const val = (local: string, value: string | number | undefined) => ({ name: ooxmlName('', local, ''), value: String(value) });
        const a = (local: string, children: OoxmlXmlElement[] = [], attrs: OoxmlXmlAttribute[] = []) => ooxmlElement(ooxmlName('a', local, dml), attrs, children);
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
      // Retain the native table subtree (including vendor-specific border
      // styles) inside an ignorable extension while the table is hidden.
      const retained = retainedChartTable(plotArea);
      if (retained) {
        const list = firstChild(plotArea,'extLst');
        removeNode(list,retained.ext);
        if (!elementChildren(list).length) removeNode(plotArea,list);
      }
      if (edit.flags === null) {
        if (!current) break;
        removeNode(plotArea,current);
        const list = ensure(plotArea,'extLst',[]);
        const wrapper = ooxmlElement(ooxmlName('mkTable','hiddenTable',chartTableExtension),[
          ...current.attributes, { name:ooxmlName('xmlns','mkTable','http://www.w3.org/2000/xmlns/'),value:chartTableExtension },
        ],current.children);
        const extension = chartElement('ext',[wrapper]);
        setOoxmlAttribute(extension,ooxmlName('','uri',''),chartTableExtension);
        list.children.push(extension);
        break;
      }
      const table = current ?? chartElement('dTable',retained?.table.children ?? []);
      if (!current && retained) table.attributes.push(...retained.table.attributes.filter(attr =>
        attr.name.namespaceUri !== 'http://www.w3.org/2000/xmlns/' || attr.name.localName !== 'mkTable'));
      for (const field of PPTX_CHART_DATA_TABLE_FLAGS) {
        if (edit.flags[field] !== undefined) upsert(table, TABLE_FLAGS[field], edit.flags[field] ? '1' : '0', TABLE_ORDER);
      }
      if (!plotArea) throw new Error('PPTX chart has no plot area');
      if (!current) insertBeforeNamedChildren(plotArea, table, ['spPr', 'extLst']);
      break;
    }
  }
  writeArchiveText(entries, part, serializeOoxmlXml(document));
}
