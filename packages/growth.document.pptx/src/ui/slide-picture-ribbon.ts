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
import { element, icon } from '@mokrew/workbench/ui/elements';
import { numeric, object, records, type Fields } from '@mokrew/contracts/field-values';
import { type Caption } from '@mokrew/workbench/ui/values';

type PictureCommand = (kind: string, patch: Fields) => SlideCommand | undefined;

export function pictureAdjustments(tools: OfficeTools<SlideCommand>, enabled: boolean, luminance: Fields | undefined,
  command: PictureCommand, brightness: HTMLButtonElement, contrast: HTMLButtonElement) {
  const step = (label: Caption, key: 'brightness' | 'contrast', delta: number) => {
    const prior = numeric(luminance?.[key]);
    const next = Math.min(100, Math.max(-100, prior + delta));
    const button = tools.command(label, delta > 0 ? 'plus' : 'minus',
      enabled && next !== prior ? command('setImageLuminance', { [key]: next }) : undefined, { compact: true });
    button.dataset.hint = tools.label(label) + ' · ' + prior + '% → ' + next + '%';
    return button;
  };
  return tools.rows(
    [brightness, step(['增加亮度', 'Increase brightness'], 'brightness', 5), step(['降低亮度', 'Decrease brightness'], 'brightness', -5)],
    [contrast, step(['增加对比度', 'Increase contrast'], 'contrast', 5), step(['降低对比度', 'Decrease contrast'], 'contrast', -5)]);
}

export function pictureStyleTools(tools: OfficeTools<SlideCommand>, shape: Fields, command: PictureCommand) {
  const editable = shape.canEditPictureEffects === true && !object(shape.locks).noSelect;
  const preset = (color: string, width: number, distance: number) => {
    if (!editable) return;
    const outline = command('setShapeStyle', { line: { color, width, dash: 'solid' } });
    const shadow = command('setPictureEffect', { effect: 'outerShdw', settings: {
      radius: 6, color: '#152333', opacity: 42, direction: 45, distance,
    } });
    return outline && shadow ? { kind: 'document.batch', commands: [outline, shadow] } : undefined;
  };
  const presets = tools.menu(['快速样式', 'Quick styles'], 'image', [
    tools.item(['白色相框与阴影', 'White frame and shadow'], preset('#FFFFFF', 5, 5)),
    tools.item(['深色细框与阴影', 'Dark outline and shadow'], preset('#203746', 1, 3)),
    tools.item(['蓝色相框与阴影', 'Blue frame and shadow'], preset('#407CAA', 3, 4)),
  ]);
  const commands: SlideCommand[] = [];
  const resetCommand = (action: SlideCommand | undefined) => { if (action) commands.push(action) };
  if (shape.line) resetCommand(command('setShapeStyle', { line: null }));
  if (numeric(shape.transparency)) resetCommand(command('setImageTransparency', { transparency: 0 }));
  for (const { type } of records(shape.effects)) {
    if (['outerShdw', 'softEdge', 'glow', 'reflection'].includes(String(type))) {
      resetCommand(command('setPictureEffect', { effect: type, settings: null }));
    }
  }
  const reset = tools.command(['重设样式', 'Reset picture style'], 'rotate-ccw',
    editable && commands.length ? { kind: 'document.batch', commands } : undefined);
  reset.dataset.hint = tools.label(['移除边框、透明度和图片效果，保留尺寸与裁剪', 'Clear border, opacity and effects, keeping size and crop']);
  return tools.rows([presets], [reset]);
}

export function cropSplitButton(tools: OfficeTools<SlideCommand>, crop: HTMLButtonElement, precise: HTMLButtonElement) {
  const pair = element('div', 'office-slide-list-split');
  crop.classList.remove('office-compact');
  crop.append(element('span', 'office-action-label', tools.label(['裁剪', 'Crop'])));
  precise.classList.add('office-compact');
  precise.replaceChildren(icon('chevron-down'));
  precise.dataset.hint = tools.label(['精确设置裁剪边距', 'Set precise crop margins']);
  precise.setAttribute('aria-haspopup', 'dialog');
  pair.append(crop, precise);
  return pair;
}
