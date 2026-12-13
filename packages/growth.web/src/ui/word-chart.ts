import { element } from './dom.js';
import { renderOfficeChart, type OfficeChartRegion } from './office-chart.js';
import { numeric, object, records, stringValue } from './office-ribbon.js';
import type { Caption, Fields, OfficeTab } from './office-ribbon.js';
import type { OfficeView } from './office-workbench.js';
import { bindWordChartParts, type WordChartPartOptions } from './word-chart-parts.js';

export function renderWordChart(drawing: Fields, unavailable: string, edit?: WordChartPartOptions): HTMLElement {
  const chart = object(drawing.chart);
  const plots = records(chart.plots);
  const supported = chart.format === 'classic' && plots.length === 1
    && (['line', 'pie'].includes(stringValue(plots[0]?.type)) || plots[0]?.type === 'bar' && plots[0]?.direction === 'column')
    && !['stacked', 'percentStacked'].includes(stringValue(plots[0]?.grouping));
  const frame = element('span', 'word-chart');
  if (edit) frame.contentEditable = 'false';
  frame.style.width = (numeric(drawing.width) || 480) + 'pt';
  frame.style.height = (numeric(drawing.height) || 240) + 'pt';
  if (supported && records(plots[0]?.series).some(series => Array.isArray(series.values) && series.values.length)) {
    const regions: OfficeChartRegion[] | undefined = edit && [];
    const canvas = renderOfficeChart({ ...chart, name: drawing.name, seriesLegend: true }, undefined, regions);
    const image = element('img');
    image.src = canvas.toDataURL();
    image.alt = canvas.getAttribute('aria-label') ?? '';
    image.draggable = false;
    if (drawing.alt) image.setAttribute('aria-description', stringValue(drawing.alt));
    frame.append(image);
    if (edit && regions?.length) bindWordChartParts(frame, regions, plots[0]?.type === 'pie' ? { ...edit, moveLegend: undefined } : edit);
  } else {
    const placeholder = element('span', 'word-chart-fallback', stringValue(chart.title || drawing.name) || unavailable);
    placeholder.setAttribute('role', 'img');
    placeholder.setAttribute('aria-label', [unavailable, stringValue(drawing.alt)].filter(Boolean).join('. '));
    frame.append(placeholder);
  }
  return frame;
}

export function insertWordChartTool(view: OfficeView, disabled: boolean, afterParagraphId: string): HTMLElement {
  const tools = view.tools;
  return tools.form(['插入图表', 'Insert chart'], 'chart-column', [
    { id: 'title', label: ['标题', 'Title'], value: tools.label(['图表', 'Chart']) },
    { id: 'type', label: ['类型', 'Type'], value: 'bar', options: [
      ['bar', ['柱形图', 'Column']], ['line', ['折线图', 'Line']], ['pie', ['饼图', 'Pie']],
    ] },
    { id: 'name', label: ['系列名称', 'Series name'], value: tools.label(['系列 1', 'Series 1']) },
    { id: 'data', label: ['每行填写一组分类与数值，用制表符分隔', 'One category and value per line, separated by a tab'],
      type: 'textarea', value: tools.label(['分类 A\t12\n分类 B\t18\n分类 C\t15', 'Category A\t12\nCategory B\t18\nCategory C\t15']) },
  ], disabled ? undefined : values => {
    const data = (values.data ?? '').trim().split(/\r?\n/u).map(line => line.split('\t'));
    if (!values.name?.trim() || data.some(row => row.length !== 2 || !row[0]?.trim() || !row[1]?.trim() || !Number.isFinite(Number(row[1])))) {
      throw new Error(tools.label(['请为每个分类填写一个有效数值', 'Enter one valid number for every category']));
    }
    return { kind: 'word.insertChart', title: values.title ?? '', chartType: values.type,
      ...(afterParagraphId ? { afterParagraphId } : {}),
      series: [{ name: values.name.trim(), categories: data.map(row => row[0]!.trim()), values: data.map(row => Number(row[1])) }],
    };
  });
}

export function wordChartRibbon(view: OfficeView, drawing: Fields, readOnly: boolean): OfficeTab {
  const tools = view.tools;
  const chart = object(drawing.chart);
  const drawingId = stringValue(drawing.drawingId);
  const update = (changes: Fields) => ({ kind: 'word.updateChart', drawingId, ...changes });
  const plots = records(chart.plots);
  const primary = plots[0];
  const grouping = stringValue(primary?.grouping);
  const column = primary?.type === 'bar' && primary.direction === 'column';
  const classic = chart.format === 'classic';
  const editableSeries = classic && object(chart.workbook).kind === 'embedded'
    ? plots.flatMap((plot, plotIndex) => records(plot.series).flatMap((series, seriesIndex) => {
      const cached = Array.isArray(series.values) ? series.values : [];
      return series.valueFormula && cached.length ? [{ plotIndex, seriesIndex, series, cached }] : [];
    })) : [];
  const disabled = readOnly || !drawingId;
  const types = !disabled && classic && plots.length === 1 && (column || primary?.type === 'line')
    && (!grouping || ['clustered', 'standard'].includes(grouping))
    ? [column ? tools.item(['折线图', 'Line'], update({ chartType: 'line' }))
      : tools.item(['柱形图', 'Column'], update({ chartType: 'column' }))] : [];
  const editSeries = (source: boolean) => editableSeries.map(({ plotIndex, seriesIndex, series, cached }, index) => {
    const name = stringValue(series.name);
    const caption: Caption = name ? [name, name] : [`系列 ${index + 1}`, `Series ${index + 1}`];
    const field = source
      ? { id: 'range', label: ['工作表区域', 'Worksheet range'] as Caption, value: stringValue(series.valueFormula) }
      : { id: 'values', label: ['数据值（每行一个）', 'Values, one per line'] as Caption, type: 'textarea' as const, value: cached.join('\n') };
    return tools.form(caption, source ? 'table-2' : 'list-ordered', [field], values => {
      const data = source ? { valueFormula: values.range?.trim() } : {
        values: (values.values ?? '').trim().split(/\r?\n/u).map(row => row.trim() ? Number(row) : NaN),
      };
      return update({ embeddedSeries: { plotIndex, seriesIndex, ...data } });
    });
  });
  return { ...tools.tab('word-chart', ['图表设计', 'Chart design'],
    tools.group(['图表', 'Chart'],
      tools.form(['图表标题', 'Chart title'], 'text', [
        { id: 'title', label: ['标题', 'Title'], value: stringValue(chart.title) },
      ], disabled || !chart.format ? undefined : values => update({ title: values.title ?? '' })),
      tools.menu(['更改图表类型', 'Change chart type'], 'chart-column', types)),
    ...(!disabled && editableSeries.length ? [
      tools.group(['数据来源', 'Data source'], ...editSeries(true)),
      tools.group(['编辑数据', 'Edit data'], ...editSeries(false),
      ...editableSeries.flatMap(({plotIndex,seriesIndex,series,cached})=>{
        if(!series.categoryFormula||!Array.isArray(series.categories)||series.categories.length!==cached.length||
            !series.categories.every(v=>typeof v==='string'&&!/[\r\n]/u.test(v)))return [];
        const title=stringValue(series.name)||String(seriesIndex+1);
        return [tools.form(['分类标签 · '+title,'Categories · '+title],'list-ordered',[
          {id:'labels',label:['分类（每行一个，共用此区域的系列将同步）','One category per line, shared series update together'],
            type:'textarea',value:series.categories.join('\n')},
        ],values=>update({embeddedSeries:{plotIndex,seriesIndex,categories:(values.labels??'').split(/\r?\n/u)}}))];
      })),
    ] : [])), contextual: true };
}
