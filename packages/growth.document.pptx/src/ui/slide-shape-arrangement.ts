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
import type { SlideCommand } from './slide-command.js';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { stringValue, numeric, object, type Fields } from '@mokrew/contracts/field-values';
import { type Caption } from '@mokrew/workbench/ui/values';

// Match the first picked object's physical size. The shape tree may be
// ordered by z position, which is independent of the user's selection order.
export function matchingShapeSize(shapes: Fields[], first: string | undefined, slideId: string, dimension: 'width'|'height') {
  const reference = shapes.find(item=>item.id===first);
  const size = numeric(object(reference?.bounds)[dimension]);
  if (!reference || size <= 0 || shapes.length < 2) return;
  const other = dimension==='width' ? 'height' : 'width';
  const commands: SlideCommand[] = [];
  for (const item of shapes) {
    const bounds = object(item.bounds), locks = object(item.locks);
    const prior = numeric(bounds[dimension]);
    if (prior===size) continue;
    if (prior <= 0 || locks.noResize || item.type==='table' || item.type==='connector') return;
    if (typeof bounds.x !== 'number' || typeof bounds.y !== 'number' ||
      typeof bounds.width !== 'number' || typeof bounds.height !== 'number') return;
    const next = { ...bounds, x: bounds.x, y: bounds.y, width: bounds.width, height: bounds.height, [dimension]:size };
    if (locks.noChangeAspect) {
      const scaled = Math.round(numeric(bounds[other]) * size / prior);
      if (!Number.isSafeInteger(scaled) || scaled < 1) return;
      next[other] = scaled;
    }
    commands.push({ kind:'presentation.setShapeTransform', slideId, shapeId:stringValue(item.id), bounds:next });
  }
  return commands.length ? { kind:'document.batch', commands } : undefined;
}

export function shapeGridSettings(tools: OfficeTools<SlideCommand>, view: Fields, edit: (properties: Fields) => SlideCommand,
  options: { grid: boolean; follow: boolean; update: (grid: boolean, follow: boolean) => void }) {
  const spacing = object(view.gridSpacing);
  const toggle = (id: string, caption: Caption, enabled = view[id] === true) => ({
    id, label: tools.label(caption), value: String(enabled),
    options: [{ value: 'true', label: tools.label(['开','On']) }, { value: 'false', label: tools.label(['关','Off']) }],
  });
  const value = (id: string) => numeric(spacing[id]) || 76200;
  // Round only the displayed value. An unchanged field retains the original EMU pitch.
  const centimeters = (id: string) => String(Math.max(.01, Math.round(value(id) / 3600) / 100));
  const field = (id: string, caption: Caption) => ({
    id, label: tools.label(caption), type: 'number', min: '0.01', step: '0.01', value: centimeters(id),
  });
  const anchor = { x: Math.max(12, window.innerWidth / 2 - 145), y: 60, width: 1, height: 1 };
  tools.app.form(anchor, [
    toggle('snapToGrid', ['吸附到网格','Snap to grid']),
    field('width', ['水平间距（厘米）','Horizontal spacing (cm)']), field('height', ['垂直间距（厘米）','Vertical spacing (cm)']),
    toggle('grid', ['屏幕上显示网格','Show grid on screen'], options.grid),
    toggle('showGuides', ['显示参考线','Show guides']), toggle('snapToObjects', ['智能对齐线','Smart guides']),
    toggle('follow', ['对象随参考线移动','Move objects with guides'], options.follow),
  ], async values => {
    const length = (id: string) => values[id] === centimeters(id) ? value(id) : Math.round(Number(values[id]) * 360000);
    const width = length('width'), height = length('height');
    if (![width, height].every(v => Number.isSafeInteger(v) && v > 0)) {
      throw new RangeError(tools.label(['网格间距必须大于零', 'Grid spacing must be greater than zero']));
    }
    const flags = { snapToGrid: values.snapToGrid === 'true', snapToObjects: values.snapToObjects === 'true',
      showGuides: values.showGuides === 'true' };
    if (width !== value('width') || height !== value('height')
      || Object.entries(flags).some(([key, on]) => on !== (view[key] === true))) {
      await tools.dispatch(edit({ gridSpacing: { width, height }, ...flags }));
    }
    options.update(values.grid === 'true', values.follow === 'true');
  }, tools.label(['确定','OK']), undefined, { label: tools.label(['网格和参考线', 'Grid and guides']) });
}
