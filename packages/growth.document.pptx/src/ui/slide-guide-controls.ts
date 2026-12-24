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
import { choice, finite, flag, list, optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import type { SlideGuide } from './slide-command.js';
import type { Anchor, MenuAction } from '@mokrew/workbench/ui/elements';
import { itemAt, numeric, solidColor, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export const readSlideGuides = reader(list(shape<SlideGuide>({
  orientation: choice('vertical', 'horizontal'), position: finite,
  id: optional(finite), name: optional(text), userDrawn: optional(flag), locked: optional(flag),
  color: optional(text), transparency: optional(finite), colorSourceId: optional(finite),
})), 'PPTX guides');

export function slideGuideLabel(app: Workbench, guide: Fields): string {
  const name = stringValue(guide.name);
  const orientation = officeLabel(app, guide.orientation === 'horizontal' ? ['水平', 'Horizontal'] : ['垂直', 'Vertical']);
  return [name, orientation, numeric(guide.position) / 12_700 + ' pt'].filter(Boolean).join(' · ');
}

export function slideGuidePaint(guide: Fields): string {
  const color = solidColor(guide.color);
  const transparency = numeric(guide.transparency);
  return color && transparency > 0 ? `color-mix(in srgb, ${color} ${100 - transparency}%, transparent)` : color;
}

export function slideGuideActions(app: Workbench, anchor: Anchor, guides: readonly SlideGuide[], index: number,
  limit: number, commit: (guides: SlideGuide[]) => void | Promise<void>): MenuAction[] {
  const guide = itemAt(guides, index);
  const locked = guide.locked === true;
  const label = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const replace = (next: SlideGuide) => commit(guides.map((item, at) => at === index ? next : item));
  const withoutColor = () => {
    const next = { ...guide };
    delete next.color;
    delete next.colorSourceId;
    delete next.transparency;
    return next;
  };
  return [
    { label: label('复制参考线', 'Duplicate guide'), icon: 'copy-plus', run: () => app.act(() => {
      const position = numeric(guide.position);
      const offset = Math.min(12 * 12_700, limit / 2);
      const next = position + offset <= limit ? position + offset : position - offset;
      const duplicate: SlideGuide = { ...guide, position: Math.max(0, Math.min(limit, Math.round(next))) };
      delete duplicate.id;
      delete duplicate.locked;
      if (guide.id !== undefined) duplicate.userDrawn = true;
      return commit([...guides, duplicate]);
    }) },
    { label: label('参考线颜色', 'Guide color'), icon: 'paint-bucket', run: () => {
      app.form(anchor, [{ id: 'color', label: label('颜色', 'Color'), type: 'color',
        value: solidColor(guide.color) || '#616C7A' }], values => values.color === undefined ? undefined : replace({ ...withoutColor(), color: values.color }));
    } },
    { label: label('使用工作台参考线颜色', 'Use workspace guide color'), icon: 'palette',
      disabled: !guide.color && guide.colorSourceId === undefined, run: () => app.act(() => replace(withoutColor())) },
    { label: locked ? label('解除锁定', 'Unlock guide') : label('锁定参考线', 'Lock guide'),
      icon: locked ? 'lock-open' : 'lock', run: () => app.act(() => replace({ ...guide, locked: !locked })) },
    { label: label('删除参考线', 'Remove guide'), icon: 'trash-2', danger: true, disabled: locked,
      run: () => app.act(() => commit(guides.filter((_, at) => at !== index))) },
  ];
}
