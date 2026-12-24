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
import {
  choice, either, finite, flag, list, nullable, optional, reader, shape, strings, text, valuesOf,
} from '@mokrew/contracts/response-checks';
import { pptxChartTypes } from '@mokrew/pptx-shared/pptx-chart-types';
import { PPTX_CHART_LEGEND_POSITIONS, PPTX_CHART_MARKER_SYMBOLS } from '../ast/chartAppearance.js';

// The generic edit envelope is also used for inverse and internal edits. Check
// each external payload before passing it to a command-specific editor. These
// structural checks don't replace range, ownership and source checks there.
const target = { slideId: text, shapeId: text };
const optionalNumber = optional(finite);
const optionalText = optional(text);
const optionalFlag = optional(flag);
const bounds = shape({ x: finite, y: finite, width: finite, height: finite });

export const readShapeMerge = reader(shape({
  kind: choice('presentation.mergeShapes'), slideId: text, shapeIds: strings,
  operation: choice('union', 'intersect', 'subtract', 'combine', 'fragment'),
}), 'PPTX shape merge');

export const readPaper = reader(either(
  shape({ kind: choice('presentation.setHandoutPaper'), masterPartPath: text, width: finite, height: finite }),
  shape({ kind: choice('presentation.setAuxiliaryMasterPlaceholder'), masterPartPath: text, shapeId: text,
    type: optionalText, bounds: optional(bounds), visible: optionalFlag }),
), 'PPTX paper edit');

export const readIconPaint = reader(shape({
  kind: choice('presentation.setSvgPaint'), ...target, resourceId: text, sourceHash: text,
  paint: shape({ channel: choice('fill', 'stroke'), color: text, width: optionalNumber }),
  targets: list(finite), paintedHash: text, mimeType: text, dataBase64: text,
}), 'PPTX SVG paint');

const rotation = { latitude: optionalNumber, longitude: optionalNumber, revolution: optionalNumber };
const bevel = optional(nullable(shape({ preset: optionalText, width: optionalNumber, height: optionalNumber })));
const color3d = optional(nullable(text));
export const readDrawing3d = reader(either(
  shape({ shapeId: text, aspect: choice('format'), settings: nullable(shape({
    depth: optionalNumber, extrusion: optionalNumber, contourWidth: optionalNumber,
    material: optionalText, bevelTop: bevel, bevelBottom: bevel, extrusionColor: color3d, contourColor: color3d,
  })) }),
  shape({ shapeId: text, aspect: choice('rotation'), settings: nullable(shape({
    ...rotation, preset: optionalText, fieldOfView: optionalNumber, zoom: optionalNumber,
  })) }),
  shape({ shapeId: text, aspect: choice('lighting'), settings: nullable(shape({
    ...rotation, rig: optionalText, direction: optionalText,
  })) }),
), 'PPTX 3D settings');

const point = { point: finite, x: optionalNumber, y: optionalNumber };
const path = { kind: choice('presentation.editShapePath'), path: finite, step: finite };
export const readShapeGeometry = reader(either(
  shape({ kind: choice('presentation.setShapePreset'), preset: text }),
  shape({ kind: choice('presentation.setShapeAdjustment'), handle: finite, values: valuesOf(finite) }),
  shape({ kind: choice('presentation.setShapePathPoint'), path: finite, step: finite, ...point }),
  shape({ ...path, action: choice('move'), ...point }),
  shape({ ...path, action: choice('insert'), position: finite }),
  shape({ ...path, action: choice('delete') }),
  shape({ ...path, action: choice('mode'), mode: choice('corner', 'smooth', 'symmetric') }),
), 'PPTX shape geometry edit');

export const readChartExtension = reader(shape({
  ...target, action: choice('remove', 'setFormat'), fieldId: text, formatCode: optionalText,
}), 'PPTX chart extension');

const seriesSource = { ...target, kind: choice('presentation.setChartSeriesSource'), seriesIndex: finite };
export const readChartSource = reader(either(
  shape({ ...seriesSource, action: choice('transpose', 'earlier', 'later', 'remove') }),
  shape({ ...seriesSource, sourceRange: text, categoryRange: optionalText }),
  shape({ ...target, kind: choice('presentation.addChartSeries'), sourceRange: text, nameRange: text }),
), 'PPTX chart series source');

const axis = choice('category', 'value');
const axisId = optionalText;
const trend = shape({ type: choice('linear', 'exp', 'movingAvg'), forward: finite, period: finite, equation: flag });
const errors = shape({ type: choice('stdErr', 'stdDev', 'percentage', 'fixedVal'), value: finite,
  direction: choice('both', 'plus', 'minus') });
const adornment = either(
  shape({ element: choice('axis'), axis, visible: flag }),
  shape({ element: choice('grid'), grid: choice('majorHorizontal', 'majorVertical', 'minorVertical'), visible: flag }),
  shape({ element: choice('lines'), lines: choice('dropLines', 'hiLowLines', null) }),
  shape({ element: choice('bars'), gap: nullable(finite) }),
  shape({ element: choice('trend'), seriesIndex: finite, trend: nullable(trend) }),
  shape({ element: choice('errors'), seriesIndex: finite, errors: nullable(errors) }),
);
const element = either(
  shape({ kind: choice('title', 'legend') }),
  shape({ kind: choice('axis-title'), axis }),
  shape({ kind: choice('label'), seriesIndex: finite, pointIndex: finite }),
);
const scaleValue = optional(nullable(finite));
const scale = shape({ minimum: scaleValue, maximum: scaleValue, majorUnit: scaleValue, minorUnit: scaleValue });
const fill = { ...target, kind: choice('presentation.setChartElementFill'), color: optional(nullable(text)), scheme: optionalText };

const chartAppearance = either(
  shape({ ...target, kind: choice('presentation.setChartType'), chartType: choice(...pptxChartTypes) }),
  shape({ ...target, kind: choice('presentation.setChartLayout'), mode: choice('automatic', 'compact') }),
  shape({ ...target, kind: choice('presentation.setChartLayout'), mode: choice('element'), setting: adornment }),
  shape({ ...fill, area: choice('plot', 'area') }),
  shape({ ...fill, seriesIndex: finite, pointIndex: optionalNumber }),
  shape({ ...target, kind: choice('presentation.repairChartAxisIds') }),
  shape({ ...target, kind: choice('presentation.setChartStyle'), style: finite }),
  shape({ ...target, kind: choice('presentation.setChartTitle'), text, overlay: optionalFlag, replaceTitle: optionalFlag }),
  shape({ ...target, kind: choice('presentation.setChartElementPosition'), element, position: nullable(shape({ x: finite, y: finite })) }),
  shape({ ...target, kind: choice('presentation.setChartSeriesFilter'), hiddenSeries: list(finite) }),
  shape({ ...target, kind: choice('presentation.setChartAxisTitle'), axis, axisId, text }),
  shape({ ...target, kind: choice('presentation.setChartLegend'), position: nullable(choice(...PPTX_CHART_LEGEND_POSITIONS)) }),
  shape({ ...target, kind: choice('presentation.setChartDataLabels'), seriesIndex: optionalNumber,
    position: text, showValue: flag, showSeries: flag, showCategory: flag, separator: text }),
  shape({ ...target, kind: choice('presentation.setChartPointLabel'), seriesIndex: finite, pointIndex: finite,
    text: optionalText, numberFormat: optionalText }),
  shape({ ...target, kind: choice('presentation.setChartMarker'), seriesIndex: finite, pointIndex: optionalNumber,
    symbol: choice(...PPTX_CHART_MARKER_SYMBOLS), size: finite }),
  shape({ ...target, kind: choice('presentation.setChartLogScale'), axisId, base: nullable(finite), bounds: optional(scale) }),
  shape({ ...target, kind: choice('presentation.setChartMinorGridlines'), axisId, visible: flag }),
  shape({ ...target, kind: choice('presentation.setChartDataTable'), visible: flag,
    horizontal: optionalFlag, vertical: optionalFlag, outline: optionalFlag, keys: optionalFlag }),
);

// Keep existing validation messages for clients that show command-specific
// hints. Numerically valid values still go through the editor's range checks.
export function readChartAppearance(value: import('../presentationTypes.js').PresentationEdit) {
  if (chartAppearance(value)) return value;
  switch (value.kind) {
    case 'presentation.setChartStyle': throw new TypeError('PPTX chart style must be an integer from 1 to 48');
    case 'presentation.setChartMinorGridlines': throw new TypeError('Choose whether to show PPTX minor gridlines');
    case 'presentation.setChartDataTable':
      if (!('visible' in value) || typeof value.visible !== 'boolean') throw new TypeError('Choose whether to show a PPTX chart data table');
      throw new TypeError('Invalid PPTX chart data table flags');
    default: throw new TypeError('Invalid PPTX chart appearance edit ' + value.kind);
  }
}
