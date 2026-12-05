import {
  canUsePptxLogScale, PPTX_CHART_DATA_TABLE_FLAGS, PPTX_CHART_MARKER_SYMBOLS, PPTX_DEFAULT_MINOR_GRIDLINES,
} from '../ast/chartAppearance.js';
import type {
  PptxChartAppearance, PptxChartAppearanceCommand, PptxChartAppearanceEdit, PptxChartDataTable, PptxChartValueAxis,
} from '../ast/chartAppearance.js';

type ChartDrawing = Readonly<{
  type: string;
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
  const finish = (edit: PptxChartAppearanceEdit, chartAppearance: PptxChartAppearance, axes = drawing.axes) => ({
    edit: Object.freeze(edit),
    drawing: Object.freeze({ ...drawing, chartAppearance: Object.freeze(chartAppearance), ...(axes ? { axes } : {}) }),
  });

  switch (command.kind) {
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
      return finish({ ...target, kind: 'chartSeriesMarker', seriesIndex, marker }, { ...appearance, series });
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
        { ...appearance, scale, logScaleAllowed: canUseLog }, axes);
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

function valueAxis(drawing: ChartDrawing, appearance: PptxChartAppearance, axisId: string | undefined): PptxChartValueAxis {
  const id = appearance.valueAxisId;
  const axes = drawing.axes?.filter(axis => axis.id === id && axis.type === 'value') ?? [];
  if (!id || (axisId !== undefined && axisId !== id) || axes.length !== 1) throw new Error('PPTX value axis was not found');
  return axes[0]!;
}
