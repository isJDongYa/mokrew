// @ts-nocheck
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { ooxmlElement, ooxmlName, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { PPTX_CHART_DATA_TABLE_FLAGS } from '../ast/chartAppearance.js';
import type { PptxChartAppearanceEdit } from '../ast/chartAppearance.js';
import { chartAxes, supportedPlot } from '../presentation/chartAppearance.js';
import { isolatedChart } from '../presentation/editorChart.js';
import { attribute, elementChildren, firstChild, insertBeforeNamedChildren, removeNode } from '../presentation/editorXmlSupport.js';

const TABLE_FLAGS = { horizontal: 'showHorzBorder', vertical: 'showVertBorder', outline: 'showOutline', keys: 'showKeys' };
const TABLE_ORDER = [...Object.values(TABLE_FLAGS), 'spPr', 'txPr', 'extLst'];
const MARKER_ORDER = ['symbol', 'size', 'spPr', 'extLst'];
const SCALE_ORDER = ['logBase', 'orientation', 'max', 'min', 'extLst'];
const GRID_BEFORE = ['title', 'numFmt', 'majorTickMark', 'minorTickMark', 'tickLblPos', 'spPr', 'txPr', 'crossAx',
  'crosses', 'crossesAt', 'crossBetween', 'majorUnit', 'minorUnit', 'dispUnits', 'extLst'];

export function writePptxChartAppearance(entries: Map<string, Uint8Array>, edit: PptxChartAppearanceEdit): void {
  const { part, document, plotArea, chartSpace, context } = isolatedChart(entries, edit);
  const plot = supportedPlot(plotArea);
  if (!plot) throw new Error('PPTX appearance editing requires a single column or line plot');
  const { prefix, namespaceUri } = chartSpace.name;
  const chartElement = (local, children = []) => ooxmlElement(ooxmlName(prefix, local, namespaceUri), [], children);
  const upsert = (owner, local, value, order) => {
    const found = firstChild(owner, local);
    const element = found ?? chartElement(local);
    setOoxmlAttribute(element, ooxmlName('', 'val', ''), String(value));
    if (!found) insertBeforeNamedChildren(owner, element, order.slice(order.indexOf(local) + 1));
  };
  const selectedAxis = id => {
    const axis = chartAxes(plotArea, plot).value;
    if (!axis || attribute(firstChild(axis, 'axId'), 'val') !== id) throw new Error('PPTX value axis changed before chart writeback');
    return axis;
  };

  switch (edit.kind) {
    case 'chartSeriesMarker': {
      const matches = elementChildren(plot, 'ser').filter((node, position) =>
        Number(attribute(firstChild(node, 'idx'), 'val') ?? position) === edit.seriesIndex);
      if (plot.name.localName !== 'lineChart' || matches.length !== 1) {
        throw new Error('PPTX marker series changed before chart writeback');
      }
      const series = matches[0];
      const current = firstChild(series, 'marker');
      const marker = current ?? chartElement('marker');
      upsert(marker, 'symbol', edit.marker.symbol, MARKER_ORDER);
      upsert(marker, 'size', edit.marker.size, MARKER_ORDER);
      if (!current) insertBeforeNamedChildren(series, marker, ['dPt', 'dLbls', 'trendline', 'errBars', 'cat', 'val', 'smooth', 'extLst']);
      break;
    }
    case 'chartValueScale': {
      const scaling = firstChild(selectedAxis(edit.axisId), 'scaling');
      if (!scaling) throw new Error('PPTX value axis scaling was not found');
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
