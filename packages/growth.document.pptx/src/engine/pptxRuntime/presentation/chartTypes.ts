import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { readPptxNegativeFill } from '../parser/chartLabelExtensions.js';
import { sheetRange } from '@mokrew/document/sheet-layout';
import { attribute, elementChildren, elementText, firstChild, firstDescendant } from './editorXmlSupport.js';
import { pptxChartSeriesNodes } from './chartSeriesFilter.js';

const SERIES_ELEMENTS = new Set(['idx', 'order', 'tx', 'spPr', 'dPt', 'dLbls', 'trendline', 'errBars', 'cat', 'val', 'extLst']);
export const PPTX_SHARED_PLOT_ELEMENTS = ['varyColors', 'ser', 'dLbls', 'axId', 'extLst'];

export function editablePptxPlotType(plotArea: OoxmlXmlElement | undefined) {
  const plots = elementChildren(plotArea).filter(({ name }) => /Chart$/u.test(name.localName));
  if (plots.length !== 1) return undefined;
  const [plot] = plots;
  const column = plot!.name.localName === 'barChart';
  if (!column && plot!.name.localName !== 'lineChart') return undefined;
  const grouping = attribute(firstChild(plot, 'grouping'), 'val') ?? (column ? 'clustered' : 'standard');
  if (grouping !== (column ? 'clustered' : 'standard')) return undefined;
  if (column && attribute(firstChild(plot, 'barDir'), 'val') !== 'col') return undefined;
  const children = new Set([...PPTX_SHARED_PLOT_ELEMENTS, 'grouping', ...(column ? ['barDir','gapWidth','overlap'] : [])]);
  if (elementChildren(plot).some(({ name }) => !children.has(name.localName) || name.namespaceUri !== plot!.name.namespaceUri)) return undefined;
  if (pptxChartSeriesNodes(plot).some(series => readPptxNegativeFill(series as Parameters<typeof readPptxNegativeFill>[0],plot as Parameters<typeof readPptxNegativeFill>[1]) || elementChildren(series).some(node => {
    // Explicit false is common on imported columns and carries no inversion to the line plot.
    if (column && node.name.localName === 'invertIfNegative' && node.name.namespaceUri === plot!.name.namespaceUri) {
      return !['0', 'false'].includes(attribute(node, 'val')!) || elementChildren(node).length > 0;
    }
    return !SERIES_ELEMENTS.has(node.name.localName);
  }))) return undefined;
  const axes = elementChildren(plot, 'axId').map(node => attribute(node, 'val'));
  if (axes.length !== 2 || new Set(axes).size !== 2
    || !axes.every(id => id && elementChildren(plotArea).some(item => /^(cat|date|val)Ax$/u.test(item.name.localName)
      && attribute(firstChild(item, 'axId'), 'val') === id))) return undefined;
  return { kind: column ? 'bar' : 'line', plot };
}

export function pptxSeriesCategories(plot: OoxmlXmlElement) {
  const plotKind = plot?.name.localName;
  const column = plotKind === 'barChart';
  if (!['barChart','lineChart'].includes(plotKind)
    || (attribute(firstChild(plot,'grouping'),'val') ?? (column ? 'clustered' : 'standard')) !== (column ? 'clustered' : 'standard')
    || column && attribute(firstChild(plot,'barDir'),'val') !== 'col') return;
  const source = pptxChartSeriesNodes(plot);
  const categories = firstChild(source[0],'cat');
  const reference = firstChild(categories,'strRef') ?? firstChild(categories,'numRef');
  const formula = elementText(firstChild(reference,'f'));
  const range = formula && sheetRange(formula);
  const categoryCount = Number(attribute(firstDescendant(reference,'ptCount'),'val'));
  if (!(range as Exclude<typeof range, "" | false | 0>)?.sheet || !Number.isSafeInteger(categoryCount) || categoryCount < 1
    || (range as Exclude<typeof range, "" | false | 0>)!.end.row - (range as Exclude<typeof range, "" | false | 0>)!.start.row + (range as Exclude<typeof range, "" | false | 0>)!.end.column - (range as Exclude<typeof range, "" | false | 0>)!.start.column + 1 !== categoryCount
    || (range as Exclude<typeof range, "" | false | 0>)!.end.row !== (range as Exclude<typeof range, "" | false | 0>)!.start.row && (range as Exclude<typeof range, "" | false | 0>)!.end.column !== (range as Exclude<typeof range, "" | false | 0>)!.start.column) return;
  if (!source.every(series => {
    const other = firstChild(firstChild(series,'cat'),reference!.name.localName);
    return elementText(firstChild(other,'f')) === formula
      && Number(attribute(firstDescendant(other,'ptCount'),'val')) === categoryCount;
  })) return;
  return { source,categories,categoryCount };
}
