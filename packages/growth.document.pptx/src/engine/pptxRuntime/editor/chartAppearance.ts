import {
  canUsePptxLogScale, PPTX_CHART_DATA_TABLE_FLAGS, PPTX_CHART_LABEL_FLAGS, PPTX_CHART_LEGEND_POSITIONS,
  PPTX_CHART_MARKER_SYMBOLS, PPTX_COMPACT_CHART_LAYOUT, PPTX_DEFAULT_MINOR_GRIDLINES,
} from '../ast/chartAppearance.js';
import type {
  PptxChartAppearance, PptxChartAppearanceCommand, PptxChartAppearanceEdit, PptxChartDataTable, PptxChartValueAxis,
} from '../ast/chartAppearance.js';

type ChartDrawing = Readonly<{
  type: string;
  chartType: string;
  title?: string;
  canChangeChartType?: boolean;
  compatibility?: Readonly<{ values: readonly Readonly<{ path: string }>[]; legacyDrawing?: unknown }>;
  chartAppearance?: PptxChartAppearance;
  plots?: readonly { axisIds: readonly string[]; series: ChartDrawing['series'] }[];
  axes?: readonly PptxChartValueAxis[];
  series: readonly Readonly<{ values: readonly (number | string)[] }>[];
}>;

export function editPptxAstChartAppearance(drawing: ChartDrawing, command: PptxChartAppearanceCommand) {
  if (drawing.type === 'chart' && command.kind === 'presentation.setChartLogScale') {
    return editValueScale(drawing,command);
  }
  if (drawing.type !== 'chart' || !drawing.chartAppearance) {
    throw new Error('PPTX appearance editing requires a single column or line plot');
  }
  const appearance = drawing.chartAppearance;
  const target = { slideId: command.slideId, shapeId: command.shapeId };
  const finish = (edit: PptxChartAppearanceEdit, chartAppearance: PptxChartAppearance, changes: Partial<ChartDrawing> = {}) => ({
    edit: Object.freeze(edit),
    drawing: Object.freeze({ ...drawing, ...changes, chartAppearance: Object.freeze(chartAppearance) }),
  });

  switch (command.kind) {
    case 'presentation.setChartType': {
      const { chartType } = command;
      if (chartType !== 'line' && chartType !== 'bar') throw new TypeError('Choose a column or line chart');
      if (!drawing.canChangeChartType || appearance.hiddenSeries?.length) throw new Error('This PPTX chart cannot be safely converted between column and line');
      if (chartType === drawing.chartType) return undefined;
      const newPlot = chartType === 'bar' ? 'column' : 'line';
      const compatibility = convertedChartCompatibility(drawing, chartType);
      return finish({ ...target, kind: 'chartPlotType', chartType }, { ...appearance, plot: newPlot }, { chartType, compatibility });
    }
    case 'presentation.setChartLayout': {
      if (command.mode !== 'automatic' && command.mode !== 'compact') throw new TypeError('Choose automatic or compact PPTX chart layout');
      const layout = command.mode === 'compact' ? PPTX_COMPACT_CHART_LAYOUT : null;
      const { layout: previous, ...others } = appearance;
      if (layout === null && !previous || layout && previous
        && Object.entries(layout).every(([field, value]) => previous[field as keyof typeof previous] === value)) return undefined;
      return finish({ ...target, kind: 'chartLayout', layout }, { ...others, ...(layout ? { layout } : {}) });
    }
    case 'presentation.setChartElementFill': {
      const { seriesIndex, pointIndex, color } = command;
      const current = appearance.series.find(series => series.index === seriesIndex);
      if (!current || appearance.plot !== 'column' || (pointIndex !== undefined && !current.indices.includes(pointIndex))) {
        throw new Error('Select a column series or data point');
      }
      if (color !== null && (typeof color !== 'string' || !/^#[0-9A-F]{6}$/iu.test(color))) throw new TypeError('Expected #RRGGBB');
      const value = color?.toUpperCase();
      const { pointColors, fillColor, fillPaint, pointPaints, ...other } = current;
      const reference = pointIndex === undefined ? fillPaint : pointPaints?.[pointIndex];
      if (!reference && (pointIndex === undefined ? fillColor : pointColors?.[pointIndex]) === value) return undefined;
      const paints = { ...pointPaints };
      if (pointIndex !== undefined) delete paints[pointIndex];
      const colors = { ...pointColors };
      if (pointIndex !== undefined) {
        if (value) colors[pointIndex] = value;
        else delete colors[pointIndex];
      }
      const base = pointIndex === undefined ? value : fillColor;
      const changed = Object.freeze({ ...other, ...(base ? { fillColor: base } : {}),
        ...(fillPaint && pointIndex !== undefined ? {fillPaint} : {}),
        ...(Object.keys(paints).length ? {pointPaints:Object.freeze(paints)} : {}),
        ...(Object.keys(colors).length ? { pointColors: Object.freeze(colors) } : {}) });
      return finish({ ...target, kind: 'chartElementFill', seriesIndex, pointIndex, color: value ?? null }, {
        ...appearance, series: Object.freeze(appearance.series.map(series => series === current ? changed : series)),
      });
    }
    case 'presentation.setChartStyle': {
      if (![10, 11, 26, 27].includes(command.style)) throw new TypeError('PPTX chart style must be preset 10, 11, 26 or 27');
      if (!appearance.canSetStyle) throw new Error('PPTX chart uses an alternate style definition');
      if (appearance.style === command.style) return undefined;
      return finish({ ...target, kind: 'chartStyle', style: command.style }, { ...appearance, style: command.style });
    }
    case 'presentation.setChartTitle': {
      const text = validateChartText(command.text);
      if (text === drawing.title && Boolean(text) === appearance.titlePresent) return undefined;
      if (appearance.titleEditable === false) throw new Error('PPTX chart title has complex or linked text');
      const { titleLayout: originalLayout, ...other } = appearance;
      const next = text ? { ...appearance, titlePresent: true }
        : { ...other, titlePresent: false };
      return finish({ ...target, kind: 'chartTitle', text }, next, { title: text });
    }
    case 'presentation.setChartSeriesFilter': {
      if (!appearance.canFilterSeries || !Array.isArray(command.hiddenSeries)) throw new Error('PPTX chart does not support series filters');
      const requested = new Set(command.hiddenSeries);
      const hidden = appearance.series.filter(series => requested.has(series.index)).map(series => series.index).sort((first, second) => first - second);
      if (requested.size !== command.hiddenSeries.length || hidden.length !== requested.size || hidden.length >= appearance.series.length) {
        throw new Error('PPTX chart filter must leave at least one valid series visible');
      }
      const before = appearance.hiddenSeries ?? [];
      if (hidden.length === before.length && hidden.every(index => before.includes(index))) return undefined;
      const hiddenSeries = Object.freeze(hidden);
      const { hiddenSeries: priorHidden, ...other } = appearance;
      return finish({ ...target, kind: 'chartSeriesFilter', hiddenSeries }, hidden.length ? { ...other, hiddenSeries } : other);
    }
    case 'presentation.setChartElementPosition': {
      const { element, position } = command;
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
    case 'presentation.setChartAxisTitle': {
      const { axis } = command;
      const axisTarget = appearance.axisTitleTargets?.[axis];
      if ((axis !== 'category' && axis !== 'value') || !axisTarget || command.axisId !== undefined && command.axisId !== axisTarget.id) {
        throw new Error('PPTX chart axis was not found');
      }
      const text = validateChartText(command.text);
      const display = text.trim() ? text : '';
      if (display === appearance.axisTitles?.[axis]) return undefined;
      if (display && !axisTarget.textEditable) throw new Error('PPTX chart title or label has complex or linked text');
      return finish({ ...target, kind: 'chartAxisTitle', axis, axisId: axisTarget.id, text: display || null }, {
        ...appearance,
        axisTitles: Object.freeze({ ...appearance.axisTitles, [axis]: display }),
        ...(!display ? { axisTitleTargets: Object.freeze({
          ...appearance.axisTitleTargets, [axis]: Object.freeze({ ...axisTarget, textEditable: true }),
        }), axisTitleLayouts: Object.freeze({ ...appearance.axisTitleLayouts, [axis]: undefined }) } : {}),
      });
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
      const current = seriesIndex === undefined ? undefined : appearance.series.find(series => series.index === seriesIndex);
      if (seriesIndex !== undefined && !current) throw new Error('PPTX chart series was not found');
      const previous = current ? current.labels : appearance.labels;
      if (previous && !previous.hidden
        && Object.entries(labels).every(([field, value]) => previous[field as keyof typeof previous] === value)) return undefined;
      const settings = Object.freeze({ ...previous, ...labels, ...(previous?.hidden ? { hidden: false } : {}) });
      const edit = { ...target, kind: 'chartLabels', labels, seriesIndex } as const;
      if (!current) return finish(edit, { ...appearance, labels: settings });
      return finish(edit, { ...appearance, series: Object.freeze(appearance.series.map(series =>
        series === current ? Object.freeze({ ...series, labels: settings }) : series)) });
    }
    case 'presentation.setChartPointLabel': {
      const current = appearance.series.filter(item => item.index === command.seriesIndex);
      const { pointIndex } = command;
      if (current.length !== 1 || !Number.isSafeInteger(pointIndex) || !current[0]!.indices.includes(pointIndex)) {
        throw new Error('PPTX chart data point was not found');
      }
      const text = validateChartText(command.text);
      if (!text.trim()) throw new TypeError('Enter a non-empty PPTX chart point label');
      const chosen = current[0]!;
      const previous = chosen.points.find(item => item.index === pointIndex);
      if (previous?.text !== text && previous?.textEditable === false) throw new Error('PPTX chart title or label has complex or linked text');
      const position = appearance.plot === 'column' ? 'outEnd' : 't';
      const flags = Object.fromEntries(PPTX_CHART_LABEL_FLAGS.map(flag => [flag, false]));
      if (previous && previous.text === text && previous.position === position && !previous.hidden
        && PPTX_CHART_LABEL_FLAGS.every(flag => previous[flag] === false)) return undefined;
      const point = Object.freeze({ ...previous, ...flags, index: pointIndex, text, position,
        textEditable: previous?.textEditable ?? true, ...(previous?.hidden ? { hidden: false } : {}) });
      const points = Object.freeze(previous ? chosen.points.map(item => item === previous ? point : item) : [...chosen.points, point]);
      const series = Object.freeze(appearance.series.map(item => item === chosen ? Object.freeze({
        ...item, labels: item.labels ?? Object.freeze({}), points,
      }) : item));
      return finish({ ...target, kind: 'chartPointLabel', seriesIndex: command.seriesIndex, pointIndex, text, position },
        { ...appearance, series });
    }
    case 'presentation.setChartMarker': {
      if (appearance.plot !== 'line') throw new Error('PPTX marker editing requires a line series');
      const { seriesIndex, symbol, size } = command;
      const matches = appearance.series.filter(item => item.index === seriesIndex);
      if (matches.length !== 1) throw new Error('PPTX chart series was not found or duplicated');
      if (!PPTX_CHART_MARKER_SYMBOLS.includes(symbol) || !Number.isInteger(size) || size < 2 || size > 72) {
        throw new TypeError('Invalid PPTX series marker');
      }
      const previous = matches[0]!;
      if (previous.marker?.symbol === symbol && previous.marker.size === size) return undefined;
      const marker = Object.freeze({ symbol, size });
      const series = Object.freeze(appearance.series.map(item => item === previous ? Object.freeze({ ...item, marker }) : item));
      return finish({ ...target, kind: 'chartSeriesMarker', seriesIndex, marker }, { ...appearance, series },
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
      const { dataTable, ...others } = appearance;
      if (!command.visible) return dataTable ? finish({ ...target, kind: 'chartDataTable', flags: null }, others) : undefined;
      const values = (Object.fromEntries(PPTX_CHART_DATA_TABLE_FLAGS.map(flag => [flag, dataTable?.[flag] ?? true]))) as Record<
        keyof PptxChartDataTable, boolean>;
      const flags: Partial<typeof values> = {};
      for (const field of PPTX_CHART_DATA_TABLE_FLAGS) {
        const value = command[field];
        if (value !== undefined && typeof value !== 'boolean') throw new TypeError('Invalid PPTX chart data table flags');
        if (!dataTable || value !== undefined && value !== dataTable[field]) {
          values[field] = value ?? true;
          flags[field] = values[field];
        }
      }
      return Object.keys(flags).length ? finish({ ...target, kind: 'chartDataTable', flags: Object.freeze(flags) },
        { ...others, dataTable: Object.freeze(values) }) : undefined;
    }
  }
}

function validateChartText(value: string): string {
  if (typeof value !== 'string' || value.length > 512 || /[\u0000-\u0008\u000b\u000c\u000e-\u001f]/u.test(value)) {
    throw new TypeError('PPTX chart text must contain at most 512 valid characters');
  }
  return value;
}

function convertedChartCompatibility(drawing: ChartDrawing, next: 'line' | 'bar'): ChartDrawing['compatibility'] {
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
  return axes[0]!;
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
  if (bounds !== undefined && (!bounds || typeof bounds !== 'object' || Array.isArray(bounds) ||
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
  const axes = Object.freeze(drawing.axes!.map(item=>item===axis ? Object.freeze(nextAxis) : item));
  return {
    drawing:Object.freeze({ ...drawing,axes,...(appearance?.valueAxisId === axisId
      ? { chartAppearance:Object.freeze({ ...appearance,scale,logScaleAllowed }) } : {}) }),
    edit:Object.freeze({ kind:'chartValueScale' as const,slideId,shapeId,axisId,base,...(bounds ? { bounds } : {}) }),
  };
}
