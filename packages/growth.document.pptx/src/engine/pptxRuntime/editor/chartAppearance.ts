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
import { omitUndefined, optionalField, itemAt, isList } from '@mokrew/contracts/field-values';
import { pptxChartTypes, pptxChartRestriction, pptxChartPreview } from '@mokrew/pptx-shared/pptx-chart-types';
import {
  canUsePptxLogScale, newPptxChartSeriesFilter, validChartStyle, PPTX_CHART_DATA_TABLE_FLAGS, PPTX_CHART_LABEL_FLAGS, PPTX_CHART_LEGEND_POSITIONS,
  PPTX_CHART_MARKER_SYMBOLS, PPTX_COMPACT_CHART_LAYOUT, PPTX_DEFAULT_MINOR_GRIDLINES,
} from '../ast/chartAppearance.js';
import type {
  PptxChartSeriesFilter, PptxChartAppearance, PptxChartAppearanceCommand, PptxChartAppearanceEdit, PptxChartDataTable, PptxChartValueAxis,
} from '../ast/chartAppearance.js';

import { labelDefaults } from '../compatibility/chartLabels.js';
import { editChartAdornment } from './chartAdornment.js';
import { chartAxisIdRepair, validChartAxisId } from '../ast/chartAxisIds.js';

type ChartDrawing = Readonly<{
  type: string;
  chartType: string;
  plotOptions?: NonNullable<import('../presentationTypes.js').PresentationDrawing['plotOptions']>;
  title?: string;
  titleFormula?: string;
  canChangeChartType?: boolean;
  compatibility?: NonNullable<import('../presentationTypes.js').PresentationDrawing['compatibility']>;
  chartAppearance?: PptxChartAppearance;
  seriesFilter?: PptxChartSeriesFilter;
  plots?: NonNullable<import('../presentationTypes.js').PresentationDrawing['plots']>;
  axes?: readonly PptxChartValueAxis[];
  plotAxisIds?: readonly string[];
  series: readonly import('./chartSeries.js').Series[];
}>;

export function editPptxAstChartAppearance(drawing: ChartDrawing, command: PptxChartAppearanceCommand, themeColors: Readonly<Record<string,string | undefined>> = {}) {
  // A source ID may be negative. It is a selector, not a new definition.
  // Existing documents can still edit such an axis without rewriting its ID.
  if ('axisId' in command && command.axisId !== undefined && !validChartAxisId(command.axisId)
    && !drawing.axes?.some(axis => axis.id === command.axisId)) {
    throw new TypeError('PPTX chart axis ID must be an unsigned 32-bit integer');
  }
  if (drawing.type === 'chart' && command.kind === 'presentation.repairChartAxisIds') {
    const mapping = chartAxisIdRepair(drawing);
    if (!mapping || !drawing.axes) return;
    const replacements = new Map(mapping.map(({from, to}) => [from, to]));
    const replace = (id: string) => replacements.get(id) ?? id;
    const axes = Object.freeze(drawing.axes.map(axis => Object.freeze({ ...axis,
      id: replace(axis.id), ...optionalField('crossAxisId', axis.crossAxisId && replace(axis.crossAxisId)) })));
    const remap = (ids: readonly string[]) => Object.freeze(ids.map(replace));
    const appearance = drawing.chartAppearance;
    const targets = appearance?.axisTitleTargets;
    const next = Object.freeze({ ...drawing, axes,
      ...(drawing.plots && { plots: Object.freeze(drawing.plots.map(plot => Object.freeze({
        ...plot, axisIds: remap(plot.axisIds) }))) }),
      ...(drawing.plotAxisIds && { plotAxisIds: remap(drawing.plotAxisIds) }),
      ...(appearance && { chartAppearance: Object.freeze({ ...appearance,
        ...(appearance.valueAxisId && { valueAxisId: replace(appearance.valueAxisId) }),
        ...(targets && { axisTitleTargets: Object.freeze(Object.fromEntries(Object.entries(targets).map(
          ([role, target]) => [role, Object.freeze({ ...target, id: replace(target.id) })]))) }),
      }) }),
    });
    const edit = Object.freeze({ kind:'chartAxisIdRepair' as const, slideId:command.slideId, shapeId:command.shapeId, mapping });
    return { drawing: next, edit };
  }
  if (drawing.type === 'chart' && command.kind === 'presentation.setChartLogScale') {
    return editValueScale(drawing,command);
  }
  if (drawing.type === 'chart' && command.kind === 'presentation.setChartAxisTitle') {
    const { axis } = command;
    const appearance = drawing.chartAppearance;
    const id = command.axisId ?? appearance?.axisTitleTargets?.[axis]?.id;
    const matches = drawing.axes?.filter(item => item.id === id);
    const found = matches?.length === 1 && matches[0];
    const linked = id && (drawing.plots?.some(plot => plot.axisIds.includes(id)) ?? drawing.plotAxisIds?.includes(id));
    if (!id || !found || linked === false || !['category','value'].includes(axis)
        || (axis === 'value' ? found.type !== 'value' : !['category','date'].includes(found.type))) {
      throw new Error('PPTX chart axis was not found');
    }
    const text = validateChartText(command.text);
    const display = text.trim() ? text : '';
    if (display === (found.title ?? '')) return;
    if (display && found.titleEditable === false) throw new Error('PPTX chart title or label has complex or linked text');
    const { title, titleEditable, ...other } = found;
    const changed = Object.freeze(display ? { ...other, title:display, titleEditable:true } : other);
    const axes = Object.freeze((drawing.axes ?? []).map(item => item === found ? changed : item));
    const update = appearance?.axisTitleTargets?.[axis]?.id === id ? Object.freeze({
      ...appearance,
      axisTitles: Object.freeze({ ...appearance.axisTitles, [axis]:display }),
      ...(!display ? { axisTitleTargets: Object.freeze({
        ...appearance.axisTitleTargets, [axis]:Object.freeze({ id, textEditable:true }),
      }), axisTitleLayouts: Object.freeze({ ...appearance.axisTitleLayouts, [axis]:undefined }) } : {}),
    }) : appearance;
    return { drawing:Object.freeze(omitUndefined({ ...drawing, axes, chartAppearance:update })),
      edit:Object.freeze({ kind:'chartAxisTitle' as const, slideId:command.slideId, shapeId:command.shapeId,
        axis, axisId:id, text:display || null }) };
  }
  if (drawing.type === 'chart' && command.kind === 'presentation.setChartSeriesFilter') {
    const filter = drawing.chartAppearance ?? drawing.seriesFilter;
    if (!filter?.canFilterSeries || !isList(command.hiddenSeries)) throw new Error('PPTX chart does not support series filters');
    const requested = new Set<number>(command.hiddenSeries);
    const available = new Set(drawing.series.map(item => item.index));
    if (requested.size !== command.hiddenSeries.length || [...requested].some(id => !available.has(id))
      || requested.size >= drawing.series.length) {
      throw new Error('PPTX chart filter must leave at least one valid series visible');
    }
    if (['surface','surface-3d'].includes(drawing.chartType) && drawing.series.length - requested.size < 2) {
      throw new Error('PPTX surface chart filters must leave at least two series visible');
    }
    const hiddenSeries = Object.freeze([...requested].sort((a,b) => a-b));
    const before = filter.hiddenSeries ?? [];
    if (hiddenSeries.length === before.length && hiddenSeries.every(id => before.includes(id))) return undefined;
    const { hiddenSeries: previous, ...other } = filter;
    const next = Object.freeze(hiddenSeries.length ? { ...other, hiddenSeries } : other);
    const field = drawing.chartAppearance ? 'chartAppearance' : 'seriesFilter';
    return { edit:Object.freeze({ kind:'chartSeriesFilter' as const, slideId:command.slideId, shapeId:command.shapeId, hiddenSeries }),
      drawing:Object.freeze({ ...drawing, [field]:next }) };
  }
  if (drawing.type !== 'chart' || !drawing.chartAppearance) {
    throw new Error('PPTX appearance editing requires a single column or line plot');
  }
  const appearance = drawing.chartAppearance;
  const target = { slideId: command.slideId, shapeId: command.shapeId };
  const finish = (edit: PptxChartAppearanceEdit, chartAppearance: PptxChartAppearance, changes: Omit<Partial<ChartDrawing>, 'titleFormula' | 'compatibility'> & {
    titleFormula?: string | undefined;
    compatibility?: ChartDrawing['compatibility'];
  } = {}) => ({
    edit: Object.freeze(edit),
    drawing: Object.freeze({ ...drawing, ...changes, chartAppearance: Object.freeze(chartAppearance) }),
  });

  switch (command.kind) {
    case 'presentation.setChartType': {
      const { chartType } = command;
      if (!pptxChartTypes.includes(chartType)) throw new TypeError('Unknown PPTX chart type');
      if (!drawing.canChangeChartType || appearance.hiddenSeries?.length) throw new Error('This PPTX chart cannot be safely converted between column and line');
      if (chartType === drawing.chartType) return undefined;
      if (chartType !== 'line' && chartType !== 'bar') {
        const restriction = pptxChartRestriction(drawing, chartType);
        if (restriction) throw new Error('This PPTX chart cannot be safely converted to ' + chartType + ' (' + restriction + ')');
        const preview = pptxChartPreview(drawing,chartType);
        const compatibility = convertedChartCompatibility(drawing,String(preview.chartType));
        return { edit:Object.freeze({ ...target, kind:'chartPlotType' as const, chartType }),
          drawing:Object.freeze({ ...preview, compatibility,
            ...newPptxChartSeriesFilter(String(preview.chartType), isList(preview.series) ? preview.series.length : 0,
              !appearance.canFilterSeries, preview.direction === 'bar') }) };
      }
      const newPlot = chartType === 'bar' ? 'column' : 'line';
      const compatibility = convertedChartCompatibility(drawing, chartType);
      return finish({ ...target, kind: 'chartPlotType', chartType }, { ...appearance, plot: newPlot }, { chartType, compatibility,
        plotOptions:Object.freeze({grouping:chartType==='bar'?'clustered':'standard'}) });
    }
    case 'presentation.setChartLayout': {
      if (command.mode === 'element') {
        const change = editChartAdornment(appearance,drawing.series,command.setting);
        if (!change) return;
        const lineOnly = change.appearance.barGap !== undefined || change.appearance.dropLines || change.appearance.hiLowLines;
        return finish({ ...target,kind:'chartAdornment',setting:change.setting },change.appearance,
          lineOnly ? {canChangeChartType:false} : {});
      }
      if (command.mode !== 'automatic' && command.mode !== 'compact') throw new TypeError('Choose automatic or compact PPTX chart layout');
      const layout = command.mode === 'compact' ? PPTX_COMPACT_CHART_LAYOUT : null;
      const { layout: previous, ...others } = appearance;
      if (layout === null && !previous || layout && previous
        && (['target', 'xMode', 'yMode', 'wMode', 'hMode', 'x', 'y', 'width', 'height'] as const)
          .every(field => previous[field] === layout[field])) return undefined;
      return finish({ ...target, kind: 'chartLayout', layout }, { ...others, ...(layout ? { layout } : {}) });
    }
    case 'presentation.setChartElementFill': {
      const { scheme, color } = command;
      if (scheme !== undefined) {
        if (color !== undefined || typeof scheme !== 'string' || !/^(?:bg[12]|tx[12]|dk[12]|lt[12]|accent[1-6]|hlink|folHlink)$/u.test(scheme)) {
          throw new TypeError('Choose one PPTX chart theme color');
        }
      } else if (color !== null && (typeof color !== 'string' || !/^#[0-9a-f]{6}$/iu.test(color))) {
        throw new TypeError('Expected #RRGGBB');
      }
      const paint = scheme ? Object.freeze({ scheme, ...(themeColors[scheme] ? { color:themeColors[scheme] } : {}) }) : undefined;
      const value = color?.toUpperCase();
      const write = paint ? { ...optionalField('scheme', scheme) } : { color:value ?? null };
      if ('area' in command) {
        if (!['area','plot'].includes(command.area)) throw new TypeError('Choose a chart area or plot area');
        const key = command.area === 'area' ? 'areaColor' : 'plotColor';
        const source = command.area === 'area' ? 'areaPaint' : 'plotPaint';
        const next = { ...appearance };
        if (!paint && !next[source] && next[key] === value) return;
        if (value) next[key] = value;
        else delete next[key];
        if (paint) next[source] = paint;
        else delete next[source];
        return finish({ ...target, kind:'chartElementFill', area:command.area, ...write },next);
      }
      const { seriesIndex, pointIndex } = command;
      const current = appearance.series.find(series => series.index === seriesIndex);
      if (!current || appearance.plot !== 'column' || (pointIndex !== undefined && !current.indices.includes(pointIndex))) {
        throw new Error('Select a column series or data point');
      }
      const { pointColors, fillColor, fillPaint, pointPaints, ...other } = current;
      const reference = pointIndex === undefined ? fillPaint : pointPaints?.[pointIndex];
      if (!paint && !reference && (pointIndex === undefined ? fillColor : pointColors?.[pointIndex]) === value) return undefined;
      const paints = { ...pointPaints };
      if (pointIndex !== undefined) {
        if (paint) paints[pointIndex] = paint;
        else delete paints[pointIndex];
      }
      const colors = { ...pointColors };
      if (pointIndex !== undefined) {
        if (value) colors[pointIndex] = value;
        else delete colors[pointIndex];
      }
      const base = pointIndex === undefined ? value : fillColor;
      const seriesPaint = pointIndex === undefined ? paint : fillPaint;
      const changed = Object.freeze({ ...other, ...(base ? { fillColor: base } : {}),
        ...(seriesPaint ? {fillPaint:seriesPaint} : {}),
        ...(Object.keys(paints).length ? {pointPaints:Object.freeze(paints)} : {}),
        ...(Object.keys(colors).length ? { pointColors: Object.freeze(colors) } : {}) });
      return finish({ ...target, kind: 'chartElementFill', seriesIndex, ...optionalField('pointIndex', pointIndex), ...write }, {
        ...appearance, series: Object.freeze(appearance.series.map(series => series === current ? changed : series)),
      });
    }
    case 'presentation.setChartStyle': {
      if (!validChartStyle(command.style)) throw new TypeError('PPTX chart style must be an integer from 1 to 48');
      if (!appearance.canSetStyle) throw new Error('PPTX chart uses an alternate style definition');
      if (appearance.style === command.style && !appearance.alternateStyle?.issue) return undefined;
      if (appearance.alternateStyle) {
        const primary = command.style + 100;
        const alternateStyle = Object.freeze({ source:'office-2010' as const, primary, fallback:command.style });
        return finish({ ...target, kind:'chartStyle', style:command.style, primary },
          { ...appearance, style:command.style, alternateStyle });
      }
      return finish({ ...target, kind: 'chartStyle', style: command.style }, { ...appearance, style: command.style });
    }
    case 'presentation.setChartTitle': {
      const text = validateChartText(command.text);
      const overlay = command.overlay;
      if (overlay !== undefined && typeof overlay !== 'boolean') throw new TypeError('Choose a chart title position');
      if (!command.replaceTitle && text === drawing.title && Boolean(text) === appearance.titlePresent
        && (overlay === undefined || (Boolean(appearance.titleOverlay) === overlay && !appearance.titleLayout))) return undefined;
      if (appearance.titleEditable === false && command.replaceTitle !== true) {
        throw new Error('PPTX chart title has complex or linked text. Use replaceTitle to replace its entire content.');
      }
      const { titleLayout: originalLayout, titleOverlay, titleTextPoints, ...other } = appearance;
      const next = text ? { ...other, titlePresent:true,
        ...(!command.replaceTitle && titleTextPoints ? { titleTextPoints } : {}),
        ...(overlay === undefined ? { ...(originalLayout ? { titleLayout:originalLayout } : {}), ...(titleOverlay ? { titleOverlay } : {}) }
          : overlay ? {titleOverlay:true} : {}) }
        : { ...other, titlePresent:false };
      return finish({ ...target, kind:'chartTitle', text, ...(overlay !== undefined ? {overlay} : {}),
        ...(command.replaceTitle === true ? {replaceTitle:true} : {}) },
        { ...next, titleEditable:true }, { title:text, ...(drawing.titleFormula ? { titleFormula:undefined } : {}) });
    }
    case 'presentation.setChartElementPosition': {
      const { element, position } = command;
      if (position === null && (element?.kind === 'title' || element?.kind === 'legend')) {
        const edit = { ...target, kind:'chartElementPosition', element, position } as const;
        if (element.kind === 'title') {
          const { titleLayout, ...automatic } = appearance;
          return titleLayout && finish(edit, automatic);
        }
        if (!appearance.legend?.layout) return;
        const { layout: oldLayout, ...legend } = appearance.legend;
        return finish(edit, { ...appearance, legend:Object.freeze(legend) });
      }
      if (!element || !position || ![position.x, position.y].every(value => Number.isFinite(value) && value >= 0 && value <= 1)) {
        throw new TypeError('PPTX chart coordinates must be inside the chart');
      }
      const coordinates = Object.freeze({ x: Math.round(position.x * 1e7) / 1e7, y: Math.round(position.y * 1e7) / 1e7 });
      const layout = <T extends { xMode?: string; yMode?: string; x?: number; y?: number }>(before?: T) => {
        if (before?.xMode === 'edge' && before.yMode === 'edge' && before.x === coordinates.x && before.y === coordinates.y) return undefined;
        return Object.freeze({ ...before, xMode: 'edge', yMode: 'edge', ...coordinates });
      };
      const edit = { ...target, kind: 'chartElementPosition', element, position: coordinates } as const;
      switch (element.kind) {
        case 'title': {
          if (!appearance.titlePresent) throw new Error('PPTX chart title was not found');
          const changed = layout(appearance.titleLayout);
          return changed && finish(edit, { ...appearance, titleLayout: changed });
        }
        case 'legend': {
          if (!appearance.legend) throw new Error('PPTX chart legend was not found');
          const changed = layout(appearance.legend.layout);
          return changed && finish(edit, { ...appearance, legend: Object.freeze({ ...appearance.legend, layout: changed }) });
        }
        case 'axis-title': {
          if (!['category', 'value'].includes(element.axis) || !appearance.axisTitles?.[element.axis])
            throw new Error('PPTX chart axis title was not found');
          const changed = layout(appearance.axisTitleLayouts?.[element.axis]);
          return changed && finish(edit, { ...appearance,
            axisTitleLayouts: Object.freeze({ ...appearance.axisTitleLayouts, [element.axis]: changed }) });
        }
        case 'label': {
          const matches = appearance.series.filter(series => series.index === element.seriesIndex);
          const current = matches[0];
          if (matches.length !== 1 || !current?.indices.includes(element.pointIndex)) throw new Error('PPTX chart point was not found');
          const point = current.points.find(label => label.index === element.pointIndex);
          const flags = { ...appearance.labels, ...current.labels, ...point };
          if (flags.hidden || !(flags.text || flags.showCategory || flags.showSeries || flags.showValue)) {
            throw new Error('PPTX chart point label is not visible');
          }
          const changed = layout(point?.layout);
          if (!changed) return undefined;
          const next = Object.freeze({ textEditable: true, ...point, index: element.pointIndex, layout: changed });
          const points = Object.freeze(point ? current.points.map(label => label === point ? next : label) : [...current.points, next]);
          const series = Object.freeze(appearance.series.map(series => series === current ? Object.freeze({ ...current, points }) : series));
          return finish(edit, { ...appearance, series });
        }
        default: throw new TypeError('Unsupported PPTX chart element');
      }
    }
    case 'presentation.setChartLegend': {
      const { position } = command;
      if (position !== null && !PPTX_CHART_LEGEND_POSITIONS.includes(position)) throw new TypeError('Invalid PPTX chart legend position');
      const { legend, ...others } = appearance;
      if (position === null && !legend || position === legend?.position && !legend.layout) return undefined;
      const next = position === null ? others : { ...others, legend: Object.freeze({ position, overlay: legend?.overlay ?? false }) };
      return finish({ ...target, kind: 'chartLegend', position }, next);
    }
    case 'presentation.setChartDataLabels': {
      const { position, showValue, showSeries, showCategory, separator, seriesIndex } = command;
      const positions = appearance.plot === 'column' ? ['ctr', 'inEnd', 'inBase', 'outEnd'] : ['ctr', 't', 'b', 'l', 'r'];
      if (!positions.includes(position) || ![showValue, showSeries, showCategory].every(value => typeof value === 'boolean')
        || typeof separator !== 'string' || separator.length > 32) throw new TypeError('Invalid PPTX data label settings');
      validateChartText(separator);
      const labels = Object.freeze({ position, showValue, showSeries, showCategory, separator });
      if (seriesIndex !== undefined && !appearance.series.some(s => s.index === seriesIndex)) {
        throw new Error('PPTX chart series was not found');
      }
      const defaults = labelDefaults(appearance.labels);
      const fields = ['position', 'showValue', 'showSeries', 'showCategory', 'separator'] as const;
      const changed = (current: typeof appearance.labels, inherited = false) => {
        // A plot edit must reach conflicting series defaults. Keep inherited
        // fields implicit when the series has only point overrides or formatting.
        const { hidden, ...settings } = current ?? {};
        if (hidden === undefined && !fields.some(key =>
          (!inherited || settings[key] !== undefined) && settings[key] !== labels[key])) return current;
        return Object.freeze({ ...defaults, ...settings, ...labels });
      };
      const plotLabels = seriesIndex === undefined ? changed(appearance.labels) : appearance.labels;
      const plot = plotLabels !== appearance.labels;
      const indices: number[] = [];
      const series = appearance.series.map(item => {
        if (seriesIndex !== undefined && item.index !== seriesIndex) return item;
        const settings = changed(item.labels, seriesIndex === undefined);
        if (settings === item.labels) return item;
        if (appearance.series.some(other => other !== item && other.index === item.index)) {
          throw new Error('PPTX chart series is ambiguous');
        }
        indices.push(item.index);
        return Object.freeze(omitUndefined({ ...item, labels: settings }));
      });
      if (!plot && !indices.length) return undefined;
      return finish({ ...target, kind: 'chartLabels', plot, labels, defaults, series: Object.freeze(indices) },
        omitUndefined({ ...appearance, ...(plot && { labels: plotLabels }), series: Object.freeze(series) }));
    }
    case 'presentation.setChartPointLabel': {
      const current = appearance.series.filter(item => item.index === command.seriesIndex);
      const { pointIndex } = command;
      if (current.length !== 1 || !Number.isSafeInteger(pointIndex) || !itemAt(current, 0).indices.includes(pointIndex)) {
        throw new Error('PPTX chart data point was not found');
      }
      const chosen = itemAt(current, 0);
      const previous = chosen.points.find(item => item.index === pointIndex);
      if (command.numberFormat !== undefined) {
        const code = command.numberFormat;
        if (command.text !== undefined || typeof code !== 'string' || !/^(?:#,##)?0(?:\.0{1,6})?%?$/u.test(code)) {
          throw new TypeError('Choose a numeric PPTX data label format independently of literal label text');
        }
        const labels = drawing.series.find(entry => entry.index === command.seriesIndex)?.labelExtensions;
        const overrides = labels?.points?.find(item => item.index === pointIndex);
        // Do not hide a linked field, a range-derived value or a literal label
        // beneath a numeric override that cannot affect its displayed text.
        if (chosen.points.filter(p => p.index === pointIndex).length > 1 || previous?.hidden !== undefined
          || previous?.text !== undefined || previous?.textEditable === false || chosen.labels?.hidden
          || appearance.labels?.hidden || labels?.group?.text !== undefined || overrides?.forSave
          || overrides?.text !== undefined || (overrides?.showRange ?? labels?.group?.showRange)) {
          throw new Error('PPTX point has a hidden, literal, linked or ambiguous data label');
        }
        if (previous?.numberFormat?.code === code && previous.numberFormat.sourceLinked === false && previous.showValue) return;
        const point = Object.freeze({ textEditable:true, ...previous, index:pointIndex, showValue:true,
          numberFormat:Object.freeze({code,sourceLinked:false}) });
        const points = Object.freeze(previous ? chosen.points.map(p => p === previous ? point : p) : [...chosen.points,point]);
        const series = Object.freeze(appearance.series.map(s => s === chosen ? Object.freeze({
          ...s, labels:s.labels ?? Object.freeze({}), points,
        }) : s));
        return finish({ ...target, kind:'chartPointNumberFormat', seriesIndex:command.seriesIndex, pointIndex, format:code },
          { ...appearance, series });
      }
      if (typeof command.text !== 'string') throw new TypeError('Enter PPTX chart point label text or a numeric format');
      const text = validateChartText(command.text);
      if (!text.trim()) throw new TypeError('Enter a non-empty PPTX chart point label');
      if (previous?.text !== text && previous?.textEditable === false) throw new Error('PPTX chart title or label has complex or linked text');
      const position = appearance.plot === 'column' ? 'outEnd' : 't';
      const flags = Object.fromEntries(PPTX_CHART_LABEL_FLAGS.map(flag => [flag, false]));
      const bound = drawing.series.find(entry => entry.index === command.seriesIndex);
      const labels = bound?.labelExtensions;
      const previousData = labels?.points?.find(item => item.index === pointIndex);
      const overrideDefault = previousData?.forSave === true;
      const disableRange = (previousData?.showRange ?? labels?.group?.showRange) === true;
      if (!overrideDefault && !disableRange && previous && previous.text === text && previous.position === position && !previous.hidden
        && PPTX_CHART_LABEL_FLAGS.every(flag => previous[flag] === false)) return undefined;
      const { hidden, ...settings } = previous ?? {};
      const point = Object.freeze({ ...settings, ...flags, index: pointIndex, text, position,
        textEditable: previous?.textEditable ?? true });
      const points = Object.freeze(previous ? chosen.points.map(item => item === previous ? point : item) : [...chosen.points, point]);
      const series = Object.freeze(appearance.series.map(item => item === chosen ? Object.freeze({
        ...item, labels: item.labels ?? Object.freeze({}), points,
      }) : item));
      if (bound && labels && (overrideDefault || disableRange)) {
        const updated = Object.freeze({ ...previousData, index:pointIndex,
          ...(overrideDefault ? {forSave:false} : {}), ...(disableRange ? {showRange:false} : {}) });
        const points = Object.freeze(previousData && labels.points ? labels.points.map(entry => entry === previousData ? updated : entry)
          : [...labels.points ?? [], updated]);
        const changed = Object.freeze({ ...bound, labelExtensions:Object.freeze({...labels, points}) });
        return finish({ ...target, kind: 'chartPointLabel', seriesIndex: command.seriesIndex, pointIndex, text, position,
          overrideDefault, disableRange }, { ...appearance, series },
          { series:Object.freeze(drawing.series.map(entry => entry === bound ? changed : entry)) });
      }
      return finish({ ...target, kind: 'chartPointLabel', seriesIndex: command.seriesIndex, pointIndex, text, position },
        { ...appearance, series });
    }
    case 'presentation.setChartMarker': {
      if (appearance.plot !== 'line') throw new Error('PPTX marker editing requires a line series');
      const { seriesIndex, pointIndex, symbol, size } = command;
      const matches = appearance.series.filter(item => item.index === seriesIndex);
      if (matches.length !== 1) throw new Error('PPTX chart series was not found or duplicated');
      if (!PPTX_CHART_MARKER_SYMBOLS.includes(symbol) || !Number.isInteger(size) || size < 2 || size > 72) {
        throw new TypeError('Invalid PPTX series marker');
      }
      const previous = itemAt(matches, 0);
      if (pointIndex !== undefined && !previous.indices.includes(pointIndex)) throw new Error('PPTX chart point was not found');
      const prior = pointIndex === undefined ? previous.marker : previous.pointMarkers?.[pointIndex];
      if (prior?.symbol === symbol && prior?.size === size) return undefined;
      const marker = Object.freeze({ symbol, size });
      const change = pointIndex === undefined ? { marker }
        : { pointMarkers: Object.freeze({ ...previous.pointMarkers, [pointIndex]: marker }) };
      const series = Object.freeze(appearance.series.map(item => item === previous ? Object.freeze({ ...item, ...change }) : item));
      return finish({ ...target, kind: 'chartSeriesMarker', seriesIndex, marker,
        ...(pointIndex === undefined ? {} : { pointIndex }) }, { ...appearance, series },
        { canChangeChartType: false });
    }
    case 'presentation.setChartMinorGridlines': {
      const axis = valueAxis(drawing, appearance, command.axisId);
      if (typeof command.visible !== 'boolean') throw new TypeError('Choose whether to show PPTX minor gridlines');
      const { minorGridlines, ...others } = appearance;
      if (command.visible) {
        if (minorGridlines && !minorGridlines.hidden) return undefined;
        const gridlines = minorGridlines ? Object.freeze({ ...minorGridlines, hidden: false }) : PPTX_DEFAULT_MINOR_GRIDLINES;
        return finish({ ...target, kind: 'chartMinorGridlines', axisId: axis.id, gridlines }, { ...others, minorGridlines: gridlines });
      }
      return minorGridlines ? finish({ ...target, kind: 'chartMinorGridlines', axisId: axis.id, gridlines: null }, others) : undefined;
    }
    case 'presentation.setChartDataTable': {
      if (typeof command.visible !== 'boolean') throw new TypeError('Choose whether to show a PPTX chart data table');
      const { dataTable, hiddenDataTable, ...others } = appearance;
      if (!command.visible) return dataTable
        ? finish({ ...target, kind: 'chartDataTable', flags: null }, { ...others, hiddenDataTable: dataTable }) : undefined;
      const initial = (flag: keyof PptxChartDataTable) => dataTable?.[flag] ?? hiddenDataTable?.[flag] ?? true;
      const values = { horizontal: initial('horizontal'), vertical: initial('vertical'), outline: initial('outline'), keys: initial('keys') };
      const flags: Partial<typeof values> = {};
      for (const field of PPTX_CHART_DATA_TABLE_FLAGS) {
        const value = command[field];
        if (value !== undefined && typeof value !== 'boolean') throw new TypeError('Invalid PPTX chart data table flags');
        if (!dataTable || value !== undefined && value !== dataTable[field]) {
          values[field] = value ?? values[field];
          flags[field] = values[field];
        }
      }
      return Object.keys(flags).length ? finish({ ...target, kind: 'chartDataTable', flags: Object.freeze(flags) },
        { ...others, dataTable: Object.freeze(values) }) : undefined;
    }
  }
  return undefined;
}

function validateChartText(value: string): string {
  if (typeof value !== 'string' || value.length > 512 || /[\u0000-\u0008\u000b\u000c\u000e-\u001f]/u.test(value)) {
    throw new TypeError('PPTX chart text must contain at most 512 valid characters');
  }
  return value;
}

function convertedChartCompatibility(drawing: ChartDrawing, next: string): ChartDrawing['compatibility'] {
  if (!drawing.compatibility) return undefined;
  const { values, legacyDrawing } = drawing.compatibility;
  const prefix = 'plotArea/' + drawing.chartType + 'Chart/';
  const rewritten = values.flatMap(item => {
    if (!item.path.startsWith(prefix)) return [item];
    const path = item.path.slice(prefix.length);
    if (path === 'gapWidth' || path === 'overlap') return [];
    return [Object.freeze({ ...item, path: 'plotArea/' + next + 'Chart/' + path })];
  });
  return rewritten.length || legacyDrawing ? Object.freeze({
    values: Object.freeze(rewritten), ...(legacyDrawing ? { legacyDrawing } : {}),
  }) : undefined;
}

function valueAxis(drawing: ChartDrawing, appearance: PptxChartAppearance, axisId: string | undefined): PptxChartValueAxis {
  const id = appearance.valueAxisId;
  const axes = drawing.axes?.filter(axis => axis.id === id && axis.type === 'value') ?? [];
  if (!id || (axisId !== undefined && axisId !== id) || axes.length !== 1) throw new Error('PPTX value axis was not found');
  return itemAt(axes, 0);
}

function editValueScale(drawing: ChartDrawing, command: Extract<PptxChartAppearanceCommand,{ kind:'presentation.setChartLogScale' }>) {
  const { base, bounds, slideId, shapeId } = command;
  const appearance = drawing.chartAppearance;
  const axisId = command.axisId ?? appearance?.valueAxisId;
  const targets = drawing.axes?.filter(axis => axis.id === axisId);
  if (!axisId || targets?.length !== 1 || targets[0]?.type !== 'value') throw new Error('PPTX value axis was not found');
  const axis = targets[0];
  const linked = drawing.plots?.filter(plot=>plot.axisIds.includes(axisId));
  const series = linked?.length ? linked.flatMap(plot=>plot.series) :
    appearance?.valueAxisId === axisId && appearance.valueAxisHasScaling ? drawing.series : undefined;
  if (!series) throw new Error('PPTX axis has no editable plot association');
  if (base !== null && (!Number.isFinite(base) || base < 2 || base > 1000)) throw new TypeError('Invalid PPTX logarithmic base');
  const properties = ['minimum','maximum','majorUnit','minorUnit'] as const;
  if (bounds !== undefined && (!bounds || typeof bounds !== 'object' || isList(bounds) ||
    Object.keys(bounds).some(k=>!properties.some(name=>name===k)))) throw new TypeError('Invalid PPTX axis bounds');
  const nextAxis = { ...axis };
  for (const key of properties) {
    const value = bounds?.[key];
    if (value === undefined) continue;
    if (value === null) delete nextAxis[key];
    else if (!Number.isFinite(value) || Math.abs(value)>1e100 || key.endsWith('Unit') && value<=0) {
      throw new RangeError('Invalid PPTX axis interval or limit');
    } else nextAxis[key]=value;
  }
  if (base === null) delete nextAxis.logBase;
  else nextAxis.logBase = base;
  const { minimum:min, maximum:max, majorUnit:step, minorUnit:minorStep, logBase } = nextAxis;
  if (min !== undefined && max !== undefined && min >= max || step !== undefined && minorStep !== undefined && minorStep>step) {
    throw new RangeError('Invalid PPTX value axis range or interval');
  }
  const scale = Object.freeze({ ...(min !== undefined ? { min } : {}), ...(max !== undefined ? { max } : {}),
    ...(step !== undefined ? { step } : {}), ...(minorStep !== undefined ? { minorStep } : {}),
    ...(logBase !== undefined ? { logBase } : {}) });
  const logScaleAllowed = canUsePptxLogScale(series,scale);
  if (base !== null && !logScaleAllowed) throw new Error('PPTX logarithmic scale requires positive values and bounds');
  if (axis.logBase === logBase && properties.every(key=>nextAxis[key]===axis[key])) return undefined;
  const axes = Object.freeze((drawing.axes ?? []).map(item=>item===axis ? Object.freeze(nextAxis) : item));
  return {
    drawing:Object.freeze({ ...drawing,axes,...(appearance?.valueAxisId === axisId
      ? { chartAppearance:Object.freeze({ ...appearance,scale,logScaleAllowed }) } : {}) }),
    edit:Object.freeze({ kind:'chartValueScale' as const,slideId,shapeId,axisId,base,...(bounds ? { bounds } : {}) }),
  };
}
