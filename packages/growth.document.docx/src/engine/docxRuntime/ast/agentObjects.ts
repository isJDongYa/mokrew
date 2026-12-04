type Fields = Record<string, unknown>;
type ChartSeries = Fields & { name?: string; categories?: readonly string[]; values?: readonly number[] };
type Chart = { format: string; title?: string; workbook?: Fields; plots: readonly { type: string; series: readonly ChartSeries[] }[] };
export type DocxAgentDrawing = { id: string; drawingId?: string; partPath?: string; chart?: Chart };
type Block = { id?: string; runs?: readonly { image?: DocxAgentDrawing }[]; rows?: readonly { cells: readonly { blocks: readonly Block[] }[] }[] };
type Control = Fields & { contentControlId: string; text: string; dataBinding?: Fields; listItems?: readonly Fields[] };
type Style = Fields & { id: string; paragraphFormat?: Fields; runFormat?: Fields };
export type DocxAgentObjectWord = {
  blocks: readonly Block[];
  contentControls?: readonly Control[];
  styleSheet?: { styles: readonly Style[] };
};

export const docxObjectScopes = ['charts', 'controls', 'styles'] as const;
export type DocxObjectScope = typeof docxObjectScopes[number];

function compact(record: Fields | undefined, keys: readonly string[]) {
  const output: Fields = {};
  for (const key of keys) {
    const value = record?.[key];
    if (typeof value === 'string') output[key] = excerpt(value);
    else if (typeof value === 'number' || typeof value === 'boolean') output[key] = value;
  }
  return output;
}

function excerpt(text?: string, limit = 512) {
  if (text === undefined || text.length <= limit) return text;
  return text.slice(0, limit).replace(/[\uD800-\uDBFF]$/u, '') + '…';
}

function page<T>(items: readonly T[], offset: number, limit: number) {
  const end = Math.min(items.length, offset + limit);
  return { offset, total: items.length, nextOffset: end < items.length ? end : undefined, items: items.slice(offset, end) };
}

function requireObject<T>(items: readonly T[], id: string, key: (item: T) => string, scope: DocxObjectScope) {
  const result = items.find(item => key(item) === id);
  if (!result) throw new Error(`当前 Word AST 的 ${scope} 中没有对象 ${id}`);
  return result;
}

function *wordCharts(blocks: readonly Block[]): Generator<DocxAgentDrawing & { chart: Chart; paragraphId?: string }> {
  for (const block of blocks) {
    for (const { image } of block.runs ?? []) {
      if (image?.chart) yield { ...image, chart: image.chart, paragraphId: block.id };
    }
    for (const row of block.rows ?? []) for (const cell of row.cells) yield* wordCharts(cell.blocks);
  }
}

function summarizeChart({ id, drawingId, paragraphId, partPath, chart }: DocxAgentDrawing & { chart: Chart; paragraphId?: string }) {
  return {
    id: drawingId ?? id, drawingId, paragraphId, partPath, title: excerpt(chart.title), format: chart.format,
    plotTypes: [...new Set(chart.plots.map(plot => plot.type))],
    seriesCount: chart.plots.reduce((total, plot) => total + plot.series.length, 0),
    workbook: compact(chart.workbook, ['kind', 'partPath', 'relationshipId']),
  };
}

function summarizeControl(control: Control) {
  return {
    id: control.contentControlId, text: excerpt(control.text),
    ...compact(control, ['sourcePartPath', 'title', 'tag', 'type', 'lock', 'paragraphId', 'tableId', 'cellId', 'checked', 'selectedValue']),
    choiceCount: control.listItems?.length ?? 0,
  };
}

function summarizeStyle(style: Style) {
  return { id: style.id, ...compact(style, ['name', 'type', 'basedOn', 'nextStyle', 'link', 'inheritanceCycle']) };
}

export function readDocxAgentObjects(word: DocxAgentObjectWord, scope: DocxObjectScope, id: string | undefined, offset: number, limit: number): Fields {
  if (scope === 'charts') {
    const charts = [...wordCharts(word.blocks)];
    if (id === undefined) {
      const list = page(charts, offset, limit);
      return { ...list, items: list.items.map(summarizeChart) };
    }
    const drawing = requireObject(charts, id, item => item.drawingId ?? item.id, scope);
    const series = drawing.chart.plots.flatMap((plot, plotIndex) => plot.series.map((item, seriesIndex) => ({ item, plotIndex, seriesIndex })));
    const list = page(series, offset, limit);
    return { chart: summarizeChart(drawing), ...list, items: list.items.map(({ item, plotIndex, seriesIndex }) => ({
      plotIndex, seriesIndex, ...compact(item, ['name', 'nameFormula', 'categoryFormula', 'valueFormula', 'xFormula', 'yFormula', 'bubbleSizeFormula']),
      categories: item.categories?.slice(0, 8).map(value => excerpt(value, 80)), categoryCount: item.categories?.length ?? 0,
      values: item.values?.slice(0, 8), valueCount: item.values?.length ?? 0,
    })) };
  }
  if (scope === 'controls') {
    const controls = word.contentControls ?? [];
    if (id === undefined) {
      const list = page(controls, offset, limit);
      return { ...list, items: list.items.map(summarizeControl) };
    }
    const control = requireObject(controls, id, item => item.contentControlId, scope);
    const options = page(control.listItems ?? [], offset, limit);
    return { control: { ...summarizeControl(control),
      binding: compact(control.dataBinding, ['storeItemId', 'xpath', 'prefixMappings', 'connected', 'matchedNodeCount', 'customXmlPartPath', 'value']),
    }, ...options, items: options.items.map(item => compact(item, ['displayText', 'value'])) };
  }
  const styles = word.styleSheet?.styles ?? [];
  if (id === undefined) {
    const list = page(styles, offset, limit);
    return { ...list, items: list.items.map(summarizeStyle) };
  }
  const style = requireObject(styles, id, item => item.id, scope);
  return { style: { ...summarizeStyle(style),
    paragraphFormat: compact(style.paragraphFormat, ['alignment', 'leftIndent', 'rightIndent', 'firstLineIndent', 'spaceBefore', 'spaceAfter', 'lineSpacing']),
    runFormat: compact(style.runFormat, ['bold', 'italic', 'fontFamily', 'fontSize', 'color', 'underline', 'highlight']),
  } };
}
