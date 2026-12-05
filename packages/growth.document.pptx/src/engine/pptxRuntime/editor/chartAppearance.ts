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
  canChangeChartType?: boolean;
  compatibility?: Readonly<{ values: readonly Readonly<{ path: string }>[]; legacyDrawing?: unknown }>;
  chartAppearance?: PptxChartAppearance;
  axes?: readonly PptxChartValueAxis[];
  series: readonly Readonly<{ values: readonly (number | string)[] }>[];
}>;

export function editPptxAstChartAppearance(drawing: ChartDrawing, command: PptxChartAppearanceCommand) {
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
      if (!drawing.canChangeChartType) throw new Error('This PPTX chart cannot be safely converted between column and line');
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
    case 'presentation.setChartStyle': {
      if (command.style !== 10 && command.style !== 26) throw new TypeError('PPTX chart style must be preset 10 or 26');
      if (!appearance.canSetStyle) throw new Error('PPTX chart uses an alternate style definition');
      if (appearance.style === command.style) return undefined;
      return finish({ ...target, kind: 'chartStyle', style: command.style }, { ...appearance, style: command.style });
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
        }) } : {}),
      });
    }
    case 'presentation.setChartLegend': {
      const { position } = command;
      if (position !== null && !PPTX_CHART_LEGEND_POSITIONS.includes(position)) throw new TypeError('Invalid PPTX chart legend position');
      const { legend, ...others } = appearance;
      if (position === null && !legend || position === legend?.position) return undefined;
      const next = position === null ? others : { ...others, legend: Object.freeze({ position, overlay: legend?.overlay ?? false }) };
      return finish({ ...target, kind: 'chartLegend', position }, next);
    }
    case 'presentation.setChartDataLabels': {
      const { position, showValue, showSeries, showCategory, separator } = command;
      const positions = appearance.plot === 'column' ? ['ctr', 'inEnd', 'inBase', 'outEnd'] : ['ctr', 't', 'b', 'l', 'r'];
      if (!positions.includes(position) || ![showValue, showSeries, showCategory].every(value => typeof value === 'boolean')
        || typeof separator !== 'string' || separator.length > 32) throw new TypeError('Invalid PPTX data label settings');
      validateChartText(separator);
      const labels = Object.freeze({ position, showValue, showSeries, showCategory, separator });
      const previous = appearance.labels;
      if (previous && !previous.hidden
        && Object.entries(labels).every(([field, value]) => previous[field as keyof typeof previous] === value)) return undefined;
      return finish({ ...target, kind: 'chartLabels', labels }, {
        ...appearance, labels: Object.freeze({ ...previous, ...labels, ...(previous?.hidden ? { hidden: false } : {}) }),
      });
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
    case 'presentation.setChartLogScale': {
      const axis = valueAxis(drawing, appearance, command.axisId);
      const { base } = command;
      if (!appearance.valueAxisHasScaling || !appearance.scale) throw new Error('PPTX value axis scaling was not found');
      if (base !== null && (!Number.isFinite(base) || base < 2 || base > 1000)) throw new TypeError('Invalid PPTX logarithmic base');
      const canUseLog = canUsePptxLogScale(drawing.series, appearance.scale);
      if (base !== null && !canUseLog) throw new Error('PPTX logarithmic scale requires positive values and bounds');
      if (appearance.scale.logBase === (base ?? undefined)) return undefined;
      const { logBase: ignoredScaleBase, ...oldScale } = appearance.scale;
      const scale = Object.freeze({ ...oldScale, ...(base === null ? {} : { logBase: base }) });
      const { logBase: ignoredAxisBase, ...oldAxis } = axis;
      const nextAxis = Object.freeze({ ...oldAxis, ...(base === null ? {} : { logBase: base }) });
      const axes = Object.freeze(drawing.axes!.map(item => item === axis ? nextAxis : item));
      return finish({ ...target, kind: 'chartValueScale', axisId: axis.id, base },
        { ...appearance, scale, logScaleAllowed: canUseLog }, { axes });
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
