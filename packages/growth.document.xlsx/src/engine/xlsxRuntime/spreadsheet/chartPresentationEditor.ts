import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';

type XmlName = { localName: string; namespaceUri: string; qualifiedName: string; prefix: string };
type Element = { kind: 'element'; name: XmlName; attributes: { name: XmlName; value: string }[]; children: XmlNode[] };
type XmlNode = Element | { kind: 'text' | 'cdata' | 'comment' | 'processing-instruction'; value?: string };
type ChartContext = { ns: string; prefix: string; root: Element; area: Element };
type Edit = { kind: string; visibleOnly?:boolean; blanks?:string; axisId?: string; seriesIndex?: number; secondary?: boolean;
  minimum?: number | null; maximum?: number | null; position?: string; showValue?: boolean;
  showCategory?: boolean; amount?: number; endCaps?: boolean };

const valueAxes = ['catAx', 'dateAx', 'valAx', 'serAx'];
const dualAxisPlots = new Set(['barChart', 'lineChart', 'areaChart']);
const labelPlots = new Set([...dualAxisPlots, 'scatterChart', 'radarChart', 'stockChart', 'pieChart']);
const errorPlots = new Set([...dualAxisPlots, 'scatterChart', 'bubbleChart']);
const labelPositions = new Set(['ctr', 'inEnd', 'outEnd', 't', 'b', 'l', 'r', 'bestFit']);
const legendPositions = new Set(['b', 't', 'l', 'r']);

export function editChartPresentation(chart: ChartContext, edit: Edit): void {
  const { ns, prefix, root, area } = chart;
  const child = (parent: Element | undefined, local: string) => parent && firstOoxmlElement(parent, ns, local) as Element | undefined;
  const children = (parent: Element, local?: string) => childOoxmlElements(parent, ns, local) as Element[];
  const attr = (element: Element | undefined, name = 'val') => getOoxmlAttribute(element, '', name) as string | undefined;
  const value = (element: Element | undefined, name: string) => attr(child(element, name));
  const set = (element: Element, value: string | number) => setOoxmlAttribute(element, ooxmlName('', 'val', ''), String(value));
  const node = (local: string, val?: string | number, parts: Element[] = []): Element => {
    const attrs = val === undefined ? [] : [{ name: ooxmlName('', 'val', ''), value: String(val) }];
    return ooxmlElement(ooxmlName(prefix, local, ns), attrs as never[], parts as never[]) as Element;
  };

  function replace(parent: Element, local: string, replacement: Element | undefined, following: string[]) {
    const current = child(parent, local);
    if (current) parent.children.splice(parent.children.indexOf(current), 1, ...(replacement ? [replacement] : []));
    else if (replacement) {
      const next = children(parent).find(element => following.includes(element.name.localName));
      parent.children.splice(next ? parent.children.indexOf(next) : parent.children.length, 0, replacement);
    }
  }
  function requireSeries(supported: ReadonlySet<string>) {
    const matches = children(area).filter(plot => supported.has(plot.name.localName)).flatMap(plot =>
      children(plot, 'ser').filter(series => Number(value(series, 'idx')) === edit.seriesIndex).map(series => ({ plot, series })));
    if (matches.length !== 1) throw new Error('XLSX chart edit needs one compatible data series');
    return matches[0]!;
  }

  const axes = children(area).filter(axis => valueAxes.includes(axis.name.localName));
  if (edit.kind === 'sheet.setChartSecondaryAxis') {
    if (typeof edit.secondary !== 'boolean') throw new Error('XLSX secondary axis requires an explicit boolean');
    const { plot, series } = requireSeries(dualAxisPlots);
    if (plot.name.localName === 'barChart' && value(plot, 'barDir') === 'bar') throw new Error('XLSX secondary axis needs a vertical chart');
    const bound = children(plot, 'axId');
    if (bound.length !== 2) throw new Error('XLSX chart series needs two bound axes');
    const binding = new Set(bound.map(axis => attr(axis)));
    const current = axes.find(axis => axis.name.localName === 'valAx' && binding.has(value(axis, 'axId')));
    const currentPosition = value(current, 'axPos');
    if (currentPosition === (edit.secondary ? 'r' : 'l')) return;
    const find = (position: string) => axes.find(axis => axis.name.localName === 'valAx' && value(axis, 'axPos') === position);
    const selected = find(edit.secondary ? 'r' : 'l');
    let categoryId = value(selected, 'crossAx');
    let valueId = value(selected, 'axId');
    if (!valueId || !categoryId) {
      if (!edit.secondary || !current) throw new Error('XLSX primary value axis is unavailable');
      const next = Math.max(0, ...axes.map(axis => Number(value(axis, 'axId')) || 0)) + 1;
      if (next > 0xfffffffe) throw new Error('XLSX chart axis identifiers are full');
      categoryId = String(next);
      valueId = String(next + 1);
      const axis = (local: string, id: string, opposite: string, position: string, hidden: boolean) => node(local, undefined, [
        node('axId', id), node('scaling', undefined, [node('orientation', 'minMax')]), node('delete', Number(hidden)),
        node('axPos', position), node('crossAx', opposite), node('crosses', 'max'),
      ]);
      const following = children(area).find(element => ['dTable', 'spPr', 'extLst'].includes(element.name.localName));
      area.children.splice(following ? area.children.indexOf(following) : area.children.length, 0,
        axis('catAx', categoryId, valueId, 'b', true), axis('valAx', valueId, categoryId, 'r', false));
    }
    let target = plot;
    if (children(plot, 'ser').length > 1) {
      const copy = structuredClone(plot);
      copy.children = copy.children.filter(item => item.kind !== 'element' || item.name.localName !== 'ser'
        || Number(value(item, 'idx')) === edit.seriesIndex);
      plot.children.splice(plot.children.indexOf(series), 1);
      area.children.splice(area.children.indexOf(plot) + 1, 0, copy);
      target = copy;
    }
    const [first, second] = children(target, 'axId');
    set(first!, categoryId);
    set(second!, valueId);
    return;
  }
  if (edit.kind === 'sheet.setChartAxisScale') {
    const axis = axes.find(item => item.name.localName === 'valAx' && value(item, 'axId') === edit.axisId);
    const scaling = child(axis, 'scaling');
    if (!scaling) throw new Error('XLSX value axis scale was not found');
    for (const value of [edit.minimum, edit.maximum]) {
      if (value !== null && value !== undefined && !Number.isFinite(value)) throw new Error('XLSX value axis bound must be finite');
    }
    const minimum = edit.minimum === null ? undefined : edit.minimum ?? value(scaling, 'min');
    const maximum = edit.maximum === null ? undefined : edit.maximum ?? value(scaling, 'max');
    if (minimum !== undefined && maximum !== undefined && Number(minimum) >= Number(maximum))
      throw new Error('XLSX value axis maximum must be greater than its minimum');
    if (edit.maximum !== undefined) replace(scaling, 'max', edit.maximum === null ? undefined : node('max', edit.maximum), ['min', 'extLst']);
    if (edit.minimum !== undefined) replace(scaling, 'min', edit.minimum === null ? undefined : node('min', edit.minimum), ['extLst']);
    return;
  }
  if (edit.kind==='sheet.setChartDisplay') {
    const container=child(root,'chart');
    if (!container||typeof edit.visibleOnly!=='boolean'||!edit.blanks||!['gap','zero','span'].includes(edit.blanks))
      throw new Error('Invalid chart display settings');
    replace(container,'plotVisOnly',node('plotVisOnly',edit.visibleOnly?'1':'0'),['dispBlanksAs','showDLblsOverMax','extLst']);
    replace(container,'dispBlanksAs',node('dispBlanksAs',edit.blanks),['showDLblsOverMax','extLst']);
    return;
  }
  if (edit.kind === 'sheet.setChartLegend') {
    const container = child(root, 'chart');
    if (!container || !edit.position || edit.position !== 'none' && !legendPositions.has(edit.position))
      throw new Error('XLSX chart legend position is invalid');
    const legend = child(container, 'legend');
    if (edit.position === 'none') replace(container, 'legend', undefined, []);
    else if (legend) replace(legend, 'legendPos', node('legendPos', edit.position), ['legendEntry', 'layout', 'overlay', 'spPr', 'txPr', 'extLst']);
    else replace(container, 'legend', node('legend', undefined, [node('legendPos', edit.position)]), ['plotVisOnly', 'dispBlanksAs', 'showDLblsOverMax', 'extLst']);
    return;
  }
  if (edit.kind === 'sheet.setChartDataLabels') {
    const { series } = requireSeries(labelPlots);
    if (!edit.position || !labelPositions.has(edit.position) || typeof edit.showValue !== 'boolean' || typeof edit.showCategory !== 'boolean')
      throw new Error('XLSX chart data-label settings are invalid');
    let labels = child(series, 'dLbls');
    if (!labels) {
      labels = node('dLbls');
      replace(series, 'dLbls', labels, ['trendline', 'errBars', 'cat', 'val', 'xVal', 'yVal', 'bubbleSize', 'smooth', 'extLst']);
    }
    replace(labels, 'delete', undefined, []);
    replace(labels, 'dLblPos', node('dLblPos', edit.position), ['showLegendKey', 'showVal', 'showCatName', 'showSerName', 'showPercent', 'showBubbleSize', 'separator', 'showLeaderLines', 'leaderLines', 'extLst']);
    replace(labels, 'showVal', node('showVal', Number(edit.showValue)), ['showCatName', 'showSerName', 'showPercent', 'showBubbleSize', 'separator', 'showLeaderLines', 'leaderLines', 'extLst']);
    replace(labels, 'showCatName', node('showCatName', Number(edit.showCategory)), ['showSerName', 'showPercent', 'showBubbleSize', 'separator', 'showLeaderLines', 'leaderLines', 'extLst']);
    return;
  }
  if (edit.kind !== 'sheet.setChartErrorBars') throw new Error('XLSX chart presentation edit is unavailable');
  const { series } = requireSeries(errorPlots);
  if (!Number.isFinite(edit.amount) || edit.amount! < 0) throw new Error('XLSX fixed error-bar value must be a nonnegative finite number');
  const current = children(series, 'errBars').find(item => value(item, 'errDir') !== 'x');
  const error = node('errBars', undefined, [node('errDir', 'y'), node('errBarType', 'both'), node('errValType', 'fixedVal'),
    node('noEndCap', Number(edit.endCaps === false)), node('val', edit.amount)]);
  if (current) series.children.splice(series.children.indexOf(current), 1, error);
  else {
    const tail = children(series).find(element => ['cat', 'val', 'xVal', 'yVal', 'bubbleSize', 'smooth', 'shape', 'extLst'].includes(element.name.localName));
    series.children.splice(tail ? series.children.indexOf(tail) : series.children.length, 0, error);
  }
}
