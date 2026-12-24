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
import { wordValues } from './word-values.js';
import { element } from '@mokrew/workbench/ui/elements';
import { renderOfficeChart, type OfficeChartRegion } from './word-chart-render.js';
import { omitUndefined, itemAt, isList, numeric, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { OfficeField, OfficeTab } from '@mokrew/document/ui/office-ribbon';
import type { WordWorkbench } from './word-workbench.js';
import { bindWordChartParts, type WordChartPartOptions } from './word-chart-parts.js';

// The DOCX AST keeps sparse caches compact. Restore their original slots
// only for rendering and the editable grid, never as a workbook write.
function pointSlots(series:Fields, axis:'category'|'value'|'x'|'y'|'bubbleSize'):unknown[] {
  const raw = series[axis === 'category' ? 'categories' : axis==='value' ? 'values' : axis==='bubbleSize'?'bubbleSizes':axis+'Values'];
  if (!isList(raw)) return [];
  const values = wordValues(raw);
  const indexes = series[axis+'Indexes'];
  if (!isList(indexes)) return [...values];
  const count = Number(series[axis+'PointCount']);
  if (!Number.isSafeInteger(count) || count < 0 || count > 100_000) return [];
  const data = new Array<unknown>(count).fill(null);
  indexes.forEach((index: unknown,i) => {
    if (typeof index === 'number' && Number.isInteger(index) && index >= 0 && index < count) data[index] = values[i];
  });
  return data;
}

export function renderWordChart(drawing: Fields, unavailable: string, edit?: WordChartPartOptions): HTMLElement {
  const original = object(drawing.chart);
  // Only cached, ungrouped ChartEx columns without special layout
  // instructions qualify. Keep the source projection and editor untouched.
  const columns = original.format === 'chartex' && original.renderAs === 'clustered-column';
  const chart: Fields = columns ? { ...original, format:'classic', displayBlanksAs:'gap',
    plots: records(original.plots).map(plot => ({ ...plot, type:'bar', direction:'column' })) } : original;
  const plots = records(chart.plots);
  const xy=['scatter','bubble'].includes(stringValue(plots[0]?.type));
  const supported = chart.format === 'classic' && plots.length === 1
    && (xy || ['line', 'pie'].includes(stringValue(plots[0]?.type)) || plots[0]?.type === 'bar' && plots[0]?.direction === 'column')
    && !['stacked', 'percentStacked'].includes(stringValue(plots[0]?.grouping));
  const frame = element('span', 'word-chart');
  if (edit) frame.contentEditable = 'false';
  frame.style.width = (numeric(drawing.width) || 480) + 'pt';
  frame.style.height = (numeric(drawing.height) || 240) + 'pt';
  if (supported && records(plots[0]?.series).some(series => xy ? isList(series.yValues)&&series.yValues.length : isList(series.values) && series.values.length)) {
    const regions: OfficeChartRegion[] | undefined = edit && [];
    const series = records(plots[0]?.series).map(item => {
      const values = pointSlots(item,xy?'y':'value'), categories = pointSlots(item,'category');
      if(xy)return {...item,values,xValues:pointSlots(item,'x'),yValues:values,bubbleSizes:pointSlots(item,'bubbleSize')};
      const labels = { ...object(plots[0]?.dataLabels), ...object(item.dataLabels) };
      // A missing workbook cell has a positional slot but no number to
      // label. Keep explicit zeroes visible and never mutate the AST cache.
      if (Object.keys(labels).length && values.includes(null)) {
        const points = records(labels.points).filter(point => values[numeric(point.index)] !== null);
        values.forEach((value,index) => { if (value === null) points.push({index,hidden:true}) });
        labels.points = points;
      }
      return { ...item, values, categories, dataLabels: labels };
    });
    const canvas = renderOfficeChart({ ...chart, plots: [{ ...plots[0], series }],
      name: drawing.name, seriesLegend: true }, undefined, regions);
    const image = element('img');
    image.src = canvas.toDataURL();
    image.alt = canvas.getAttribute('aria-label') ?? '';
    image.draggable = false;
    const description = [stringValue(drawing.alt), canvas.getAttribute('aria-description')].filter(Boolean).join(' · ');
    if (description) image.setAttribute('aria-description', description);
    frame.append(image);
    if (edit && !columns && regions?.length) bindWordChartParts(frame, regions, plots[0]?.type === 'pie' ? omitUndefined({ ...edit, moveLegend: undefined }) : edit);
  } else {
    const placeholder = element('span', 'word-chart-fallback', stringValue(chart.title || drawing.name) || unavailable);
    placeholder.setAttribute('role', 'img');
    placeholder.setAttribute('aria-label', [unavailable, stringValue(drawing.alt)].filter(Boolean).join('. '));
    frame.append(placeholder);
  }
  return frame;
}

type ChartFields = Record<string, string>;
const invalidData: Caption = ['请为每个分类填写一个有效数值', 'Enter one valid number for every category'];

function chartSeries(values: ChartFields) {
  const data = (values.data ?? '').trim().split(/\r?\n/u).map(line => line.split('\t'));
  if (!values.name?.trim() || data.length > 10_000 ||
      data.some(row => row.length !== 2 || !row[0]?.trim() || !row[1]?.trim() || !Number.isFinite(Number(row[1])))) return;
  return { name: values.name.trim(), categories: data.map(row => itemAt(row, 0).trim()), values: data.map(row => Number(row[1])) };
}

// Keep previews entirely local to the dialog. Reuse paper rendering so changes
// to chart labels, blank cells and series colors carry through on submission.
function chartPreview(view: WordWorkbench, form: HTMLFormElement, read: () => ChartFields, draft: (fields: ChartFields) => Fields | undefined) {
  const frame = element('div', 'word-chart-preview');
  frame.setAttribute('aria-label', view.tools.label(['图表预览', 'Chart preview']));
  const refresh = () => {
    const chart = draft(read());
    frame.replaceChildren(chart ? renderWordChart({ chart, width: 204, height: 102 }, view.tools.label(['无法预览', 'Preview unavailable']))
      : view.tools.label(invalidData));
  };
  form.prepend(frame);
  form.addEventListener('input', refresh);
  form.addEventListener('change', refresh);
  refresh();
}

export function insertWordChartTool(view: WordWorkbench, disabled: boolean, afterParagraphId: string): HTMLElement {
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
    const series = chartSeries(values);
    if (!series || (values.type!=='bar'&&values.type!=='line'&&values.type!=='pie')) throw new Error(tools.label(invalidData));
    return { kind: 'word.insertChart', title: values.title ?? '', chartType: values.type,
      ...(afterParagraphId ? { afterParagraphId } : {}), series: [series] };
  }, 'position', (form, read): undefined => {
    chartPreview(view, form, read, values => {
      const series = chartSeries(values);
      return series && { format: 'classic', title: values.title, plots: [{ type: values.type, direction: 'column', series: [series] }] };
    });
  });
}

export function wordChartRibbon(view: WordWorkbench, drawing: Fields, readOnly: boolean): OfficeTab {
  const tools = view.tools;
  const chart = object(drawing.chart);
  const drawingId = stringValue(drawing.drawingId);
  const update = (changes: Fields) => ({ kind: 'word.updateChart' as const, drawingId, ...changes });
  const plots = records(chart.plots);
  const primary = plots[0];
  const grouping = stringValue(primary?.grouping);
  const column = primary?.type === 'bar' && primary.direction === 'column';
  const classic = chart.format === 'classic';
  const editableSeries = classic && object(chart.workbook).kind === 'embedded'
    ? plots.flatMap((plot, plotIndex) => records(plot.series).flatMap((series, seriesIndex) => {
      const cached = pointSlots(series,'value');
      return series.valueFormula && cached.length ? [{ plotIndex, seriesIndex, series, cached }] : [];
    })) : [];
  const disabled = readOnly || !drawingId;
  const types = !disabled && classic && plots.length === 1 && (column || primary?.type === 'line')
    && (!grouping || ['clustered', 'standard'].includes(grouping))
    ? [{ ...tools.item(column ? ['折线图', 'Line'] : ['柱形图', 'Column'], update({ chartType: column ? 'line' : 'column' })),
      leadingSample: () => renderWordChart({ ...drawing, width: 132, height: 66,
        chart: { ...chart, plots: [{ ...primary, type: column ? 'line' : 'bar', direction: 'column' }] } }, '') }] : [];
  const editSeries = (source: boolean) => editableSeries.map(({ plotIndex, seriesIndex, series, cached }, index) => {
    const name = stringValue(series.name);
    const caption: Caption = name ? [name, name] : [`系列 ${index + 1}`, `Series ${index + 1}`];
    const field: OfficeField = source
      ? { id: 'range', label: ['工作表区域', 'Worksheet range'], value: stringValue(series.valueFormula) }
      : { id: 'values', label: ['数据值（每行一个）', 'Values, one per line'], type: 'textarea' as const, value: cached.join('\n') };
    const numbers = (values: ChartFields) => (cached.includes(null) ? values.values ?? '' : (values.values ?? '').trim())
      .split(/\r?\n/u).map((row,i) => row.trim() ? Number(row) : cached[i] === null ? null : NaN);
    const control: HTMLButtonElement = tools.form(caption, source ? 'table-2' : 'list-ordered', [field], values => {
      const data = source ? { valueFormula: values.range?.trim() } : { values: numbers(values) };
      return update({ embeddedSeries: { plotIndex, seriesIndex, ...data } });
    }, 'position', source ? undefined : (form, read): undefined => {
      if (plots.length === 1) chartPreview(view, form, read, fields => {
        const values = numbers(fields);
        if (values.length !== cached.length || values.some((value, i) => cached[i] === null ? value !== null : !Number.isFinite(value))) return;
        const items = records(primary?.series).map((item, i) => i !== seriesIndex ? item
          : { ...item, values, valueIndexes: undefined });
        return { ...chart, plots: [{ ...primary, series: items }] };
      });
      // The chart can be drilled down after the ribbon is built. Resolve
      // the highlighted point when the form opens, within this document.
      const root = control.closest('.document-ribbon')?.parentElement;
      const active = root?.querySelector<HTMLElement>('.document-body [data-word-chart][data-selected]');
      if (!active || active.dataset.wordChart !== drawingId || plotIndex !== 0) return;
      const part = active.querySelector<HTMLElement>('.word-chart-part-outline:not([hidden])')?.dataset.wordChartPart;
      const match = /^point:(\d+):(\d+)$/u.exec(part ?? '');
      if (!match || Number(match[1]) !== seriesIndex) return;
      const index = Number(match[2]), area = form.querySelector('textarea');
      const rows = area?.value.split('\n');
      if (!area || !rows || index >= rows.length) return;
      const from = rows.slice(0, index).reduce((total, line) => total + line.length + 1, 0);
      const to = from + itemAt(rows, index).length;
      queueMicrotask(() => {
        if (!area.isConnected) return;
        area.focus({ preventScroll: true });
        area.setSelectionRange(from, to);
      });
    });
    return control;
  });
  const filters:{label:Caption;query:Fields}[]=[];
  for (const [plotIndex,plot] of plots.entries()) {
    for (const series of records(plot.filteredSeries)) {
      const name=stringValue(series.name)||String(numeric(series.index)+1);
      filters.push({label:['系列 · '+name,'Series · '+name],query:{kind:'series',plotIndex,index:series.index}});
    }
    for (const series of records(plot.series)) {
      const name=stringValue(series.name)||String(numeric(series.index)+1);
      for (const kind of ['title','categories']) if (series[kind==='title'?'filteredTitle':'filteredCategories'])
        filters.push({label:kind==='title'?['标题 · '+name,'Title · '+name]:['分类 · '+name,'Categories · '+name],
          query:{kind,plotIndex,index:series.index}});
    }
  }
  const properties:Record<string,Caption>={
    bubble3D:['三维气泡','3D bubble'],marker:['标记','Marker'],explosion:['扇区分离','Pie offset'],
    invertIfNegative:['负值反色','Invert negatives'],spPr:['填充和线条','Fill and line'],dLbl:['数据标签','Data label'],
    datapointuniqueidmap:['数据点标识','Data point ID'],dataDisplayOptions16:['缺失值显示','Missing value display'],
    formatcode2:['数字格式','Number format'],multiLvlStrLit:['多级分类标签','Multilevel categories'],
  };
  const custom:{label:Caption;query:Fields}[]=[];
  const extensions=records(chart.extensions);
  const refs=new Set(extensions.filter(f=>f.name==='categoryFilterExceptions'&&f.uid).map(f=>f.uid));
  for (const field of extensions) {
    const key=stringValue(field.key),signature=stringValue(field.signature),name=stringValue(field.name);
    const series=key.match(/\/ser#([0-9]+)\//u)?.[1];
    const where=stringValue(field.cell)||[series!==undefined?'S'+(Number(series)+1):'',
      field.index!==undefined?'#'+(numeric(field.index)+1):''].filter(Boolean).join(' ');
    if(name==='categoryFilterExceptions') {
      if(object(chart.workbook).kind==='embedded'&&/\/(bar|line|pie|area|radar|surface)(3D)?Chart\[/u.test(key))
        filters.push({label:['数据点 · '+where,'Data point · '+where],query:{kind:'point',key,signature}});
      continue;
    }
    if (name==='datapointuniqueidmap'&&refs.has(field.uid))continue;
    const title=properties[name];
    if(!title||name==='spPr'&&!field.source)continue;
    const host=field.format==='attribute'?['坐标轴','Axis']:field.format==='element'?['数值缓存','Value cache']:[where,where];
    const details=stringValue(field.value);
    custom.push({label:[title[0]+' · '+(host[0]||details),title[1]+' · '+(host[1]||details)],query:{key,signature}});
  }
  const filterForm=(restore:boolean)=>{
    const choices=restore?filters:custom;
    if(!choices.length)return [];
    return [tools.form(restore?['恢复筛选数据','Restore filtered data']:['重置图表项目','Reset chart item'],
      restore?'filter':'rotate-ccw',[
        {id:'selection',label:restore?['恢复项目','Item to restore']:['仅重置所选项目','Reset this item only'],
          options:choices.map(({label},i)=>[String(i),label]),value:'0'},
      ],disabled?undefined:values=>{
        const picked=choices[Number(values.selection)];
        if(!picked)throw new Error(tools.label(['请选择图表项目','Choose a chart item']));
        return update(restore?{restoreFilter:picked.query}:{removeExtension:picked.query});
      })];
  };
  return { ...tools.tab('word-chart', ['图表设计', 'Chart design'],
    tools.group(['图表', 'Chart'],
      tools.form(['图表标题', 'Chart title'], 'text', [
        { id: 'title', label: ['标题', 'Title'], value: stringValue(chart.title) },
      ], disabled || !chart.format ? undefined : values => update({ title: values.title ?? '' }), 'position', (form, read): undefined => {
        chartPreview(view, form, read, values => ({ ...chart, title: values.title }));
      }),
      tools.menu(['更改图表类型', 'Change chart type'], 'chart-column', types, false, 'position'),
      ...filterForm(true),...filterForm(false),
      ...(classic && records(chart.axes).some(axis=>Number(axis.id)<0)
        ? [tools.command(['修复轴编号','Repair axis IDs'],'rotate-cw',disabled?undefined:update({repairAxisIds:true}))] : [])),
    ...(!disabled && editableSeries.length ? [
      tools.group(['数据来源', 'Data source'], ...editSeries(true)),
      tools.group(['编辑数据', 'Edit data'], ...editSeries(false),
      ...editableSeries.flatMap(({plotIndex,seriesIndex,series,cached})=>{
        if(!series.categoryFormula||series.categoryIndexes||!isList(series.categories)||series.categories.length!==cached.length||
            !series.categories.every(v=>typeof v==='string'&&!/[\r\n]/u.test(v)))return [];
        const title=stringValue(series.name)||String(seriesIndex+1);
        return [tools.form(['分类标签 · '+title,'Categories · '+title],'list-ordered',[
          {id:'labels',label:['分类（每行一个，共用此区域的系列将同步）','One category per line, shared series update together'],
            type:'textarea',value:series.categories.join('\n')},
        ],values=>update({embeddedSeries:{plotIndex,seriesIndex,categories:(values.labels??'').split(/\r?\n/u)}}))];
      })),
    ] : [])), contextual: true };
}
