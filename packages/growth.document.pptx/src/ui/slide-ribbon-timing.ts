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
import type { SlideCommand, SlidePatch } from './slide-command.js';
import { pptxTransitionDuration } from '@mokrew/pptx-shared/pptx-transition';
import { button, element } from '@mokrew/workbench/ui/elements';
import { slideTargets } from './slide-canvas-controls.js';
import { trackPointer } from '@mokrew/workbench/ui/pointer-gesture';
import { itemAt, numeric, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { type Caption } from '@mokrew/workbench/ui/values';
import type { OfficeTools, OfficeOption } from '@mokrew/document/ui/office-ribbon';
import { animationGallery } from './slide-animation-gallery.js';
import type { MotionDrawing } from './slide-motion-path.js';
import { animationRemoval } from './slide-animation-clear.js';
import { animationPresets, animationStarts, animationDirection, rememberAnimation } from './slide-animation-pane.js';
import { slideCheck, slideNumber } from './slide-ribbon-fields.js';
import { supportedSlideEffect } from './slide-animation-playback.js';

const seconds: Caption = ['秒', 's'];
const ms = (seconds: number) => Math.round(seconds * 1000);

// This remembers only the disabled field in the current presentation window.
// In the AST, removing advTm is the only way to turn timed advance off.
const lastDelay = new WeakMap<OfficeTools<SlideCommand>, Map<string, number>>();

function transitionNumber(tools: OfficeTools<SlideCommand>, caption: Caption, value: number, step: number,
  change?: (value: number) => void) {
  const wrap = slideNumber(tools, caption, seconds, value, change);
  const field = wrap.querySelector('input');
  if (!field) return wrap;
  const group = element('span', 'office-slide-number-control');
  const arrows = element('span', 'office-slide-number-steps');
  field.replaceWith(group);
  group.append(field, arrows);
  const adjust = (sign: number) => {
    const current = Number.isFinite(field.valueAsNumber) ? field.valueAsNumber : value;
    field.value = Math.max(0, current + step * sign).toFixed(2);
  };
  const commit = () => field.dispatchEvent(new Event('change', { bubbles: true }));
  field.addEventListener('keydown', event => {
    if (!['ArrowUp','ArrowDown'].includes(event.key) || event.isComposing) return;
    event.preventDefault();
    event.stopPropagation();
    adjust(event.key === 'ArrowUp' ? 1 : -1);
    if (!event.repeat) commit();
  });
  let holding = false;
  for (const direction of [1,-1]) {
    const label = tools.label(direction > 0 ? ['增加', 'Increase'] : ['减少', 'Decrease']) + ' ' + tools.label(caption);
    const control = button(label, event => {
      if (event.detail || holding) return;
      adjust(direction);
      commit();
    }, direction > 0 ? 'chevron-up' : 'chevron-down');
    control.disabled = field.disabled;
    control.tabIndex = -1;
    control.addEventListener('pointerdown', start => {
      if (start.button !== 0 || holding || field.disabled) return;
      start.preventDefault();
      const before = field.value;
      holding = true;
      adjust(direction);
      const controller = new AbortController();
      let timer: number;
      const cancel = trackPointer(start, controller.signal, () => {}, end => {
        clearTimeout(timer);
        controller.abort();
        holding = false;
        if (end && field.isConnected) commit();
        else field.value = before;
      });
      const repeat = () => {
        if (!field.isConnected) { cancel?.(); return }
        adjust(direction);
        timer = window.setTimeout(repeat,80);
      };
      timer = window.setTimeout(repeat,420);
    });
    arrows.append(control);
  }
  return wrap;
}

export function transitionClock(tools: OfficeTools<SlideCommand>, slideId: string, transition: Fields, type: string,
  patch: (values: Fields) => SlideCommand, soundMenu: HTMLButtonElement) {
  const apply = (changes: Fields) => tools.app.act(() => tools.dispatch(patch(changes)));
  const automatic = transition.advanceAfterMs != null;
  const duration = type === 'none' && transition.durationMs == null ? 1500 : pptxTransitionDuration(transition);
  let delays = lastDelay.get(tools);
  if (!delays) { delays = new Map<string, number>(); lastDelay.set(tools, delays) }
  if (automatic) delays.set(slideId, numeric(transition.advanceAfterMs));
  const after = delays.get(slideId) ?? 0;
  return tools.group(['换片方式', 'Advance slide'],
    tools.rows([transitionNumber(tools, ['切换时长', 'Transition duration'], duration / 1000, .25,
      slideId && type !== 'none' ? value => apply({ durationMs: ms(value) }) : undefined)], [soundMenu]),
    tools.rows([slideCheck(tools, ['单击换页', 'Advance on click'], transition.advanceOnClick !== false,
      slideId ? checked => apply(!checked && !automatic
        ? { advanceOnClick:false, advanceAfterMs:after } : { advanceOnClick:checked }) : undefined)], [
      slideCheck(tools, ['自动换页', 'Advance automatically'], automatic,
        slideId ? checked => apply(checked ? { advanceAfterMs:after }
          : { advanceAfterMs:null, advanceOnClick:true }) : undefined),
      transitionNumber(tools, ['间隔', 'After'], after / 1000, 1,
        slideId && automatic ? value => apply({ advanceAfterMs: ms(value) }) : undefined),
    ]));
}

export function animationRibbon(tools: OfficeTools<SlideCommand>, slide: Fields | undefined, shapeId: string,
  active: string | undefined, current: () => Fields, preview: (effect: Fields) => void, stop: () => void,
  slides: Fields[], pages: Fields[], shapeIds: string[], width:number,height:number,draw:(type:MotionDrawing,id:string)=>void) {
  const allEffects = records(slide?.animations);
  const effects = allEffects.filter(item => shapeId && item.targetShapeId === shapeId);
  const selected = effects.find(item => item.id === active) ?? effects.at(-1);
  const mutate = (kind: string, options: SlidePatch = {}) => ({
    kind: 'presentation.' + kind, slideId: stringValue(slide?.id), animationId: stringValue(selected?.id), ...options,
  });
  const update = (patch: Fields) => tools.app.act(() => tools.dispatch(mutate('updateAnimation', patch)));
  const remove = selected ? mutate('removeAnimation') : undefined;
  const entries: OfficeOption[] = [['', ['无', 'None']], ...animationPresets.slice(0, 10)];
  const icons = ['ban', 'sparkles', 'arrow-up', 'blend', 'blinds', 'arrow-up-from-line', 'box', 'move-up', 'chart-no-axes-column-increasing', 'diamond', 'circle-dot'];
  const strip = element('div', 'office-slide-effects slide-animation-strip');
  for (const [index, [preset, caption]] of entries.entries()) {
    const pressed = Boolean(shapeId) && (preset ? selected?.preset === preset : !selected);
    const action = tools.action(caption, itemAt(icons, index), () => {
      if (!preset) {
        if (remove) tools.app.act(() => tools.dispatch(remove));
        return;
      }
      if (pressed && selected) { preview(selected); return }
      tools.app.act(async () => {
        await tools.dispatch({ kind: 'presentation.addAnimation', slideId: stringValue(slide?.id), shapeId, preset,
          durationMs: preset === 'crawl-in' ? 2500 : 500, delayMs: 0, trigger: 'onClick' });
        rememberAnimation(tools.app,preset);
        const page = current();
        const added = records(page.animations).findLast(item => item.targetShapeId === shapeId && item.preset === preset
          && !effects.some(before => before.id === item.id));
        if (page.id === slide?.id && added) preview(added);
      });
    }, { disabled: !shapeId, pressed });
    action.dataset.animationPreset = preset || 'none';
    strip.append(tools.primary(action));
    if (pressed) requestAnimationFrame(() => {
      if (action.isConnected) strip.scrollLeft = Math.max(0, action.offsetLeft - 2 * action.offsetWidth);
    });
  }
  const play = tools.action(['预览动画', 'Preview animation'], 'play', () => { if (selected) preview(selected) },
    { disabled: !selected || !supportedSlideEffect(selected), pressed: false });
  play.dataset.slideAnimationPreview = stringValue(selected?.id);
  const cancel = tools.action(['停止动画预览', 'Stop animation preview'], 'square', stop, { disabled: true, compact: true });
  cancel.dataset.slidePreviewStop = 'animation';
  const trigger = stringValue(selected?.trigger);
  const starts: OfficeOption[] = [...animationStarts];
  if (trigger === 'shapeClick') starts.push([trigger, ['单击对象', 'On object click']]);
  if (trigger === 'mediaBookmark') starts.push([trigger, ['媒体书签', 'Media bookmark']]);
  const start = tools.select(['开始', 'Start'], trigger, starts, selected && animationStarts.some(([key]) => key === trigger)
    ? next => update({ trigger: next }) : undefined);
  if (!selected) itemAt(start.options, 0).text = '—';
  const targets = slideTargets(records(slide?.elements));
  const target = targets.find(({ shape }) => shape.id === shapeId)?.shape;
  const hasText = records(target?.paragraphs).length || records(object(target?.textBody).paragraphs).length;
  const details = tools.form(['动画属性', 'Animation properties'], 'sliders-horizontal', [
    { id: 'repeat', label: ['重复次数', 'Repetitions'], type: 'number', value: stringValue(selected?.repeatTimes ?? 1) },
    { id: 'accelerate', label: ['加速（%）', 'Accelerate (%)'], type: 'number', value: stringValue(selected?.accelerate ?? 0) },
    { id: 'decelerate', label: ['减速（%）', 'Decelerate (%)'], type: 'number', value: stringValue(selected?.decelerate ?? 0) },
    { id: 'reverse', label: ['自动反向', 'Auto-reverse'], value: selected?.autoReverse ? 'yes' : 'no',
      options: [['no', ['否', 'No']], ['yes', ['是', 'Yes']]] },
  ], selected ? values => mutate('updateAnimation', {
    ...((values.reverse === 'yes') === !!selected.autoReverse ? {} : { autoReverse: values.reverse === 'yes' }),
    ...(Number(values.repeat) === (selected.repeatTimes ?? 1) ? {} : { repeatTimes: Number(values.repeat) }),
    accelerate: Number(values.accelerate), decelerate: Number(values.decelerate),
  }) : undefined);
  const build = tools.form(['文本属性', 'Text properties'], 'text', [
    { id: 'build', label: ['文字构建', 'Text build'], value: typeof selected?.textIntervalMs==='number'?'lt':stringValue(selected?.paragraphBuild ?? 'whole'), options: [
      ['whole', ['作为整个对象', 'As one object']], ['allAtOnce', ['同时显示段落', 'All paragraphs at once']], ['p', ['按段落', 'By paragraph']],
      ...(selected?.presetClass==='entr'?[['lt',['逐字播放','By letter']] as const]:[]),
    ] },
    {id:'interval',label:['逐字间隔（毫秒）','Letter interval (ms)'],type:'number',value:String(selected?.textIntervalMs??100)},
    {id:'paragraphStart',label:['起始段落（从 1 开始）','First paragraph (from 1)'],type:'number',
      value:typeof selected?.paragraphStart==='number'?String(selected.paragraphStart+1):''},
    {id:'paragraphEnd',label:['结束段落（含）','Last paragraph (inclusive)'],type:'number',
      value:typeof selected?.paragraphEnd==='number'?String(selected.paragraphEnd+1):''},
  ], selected && hasText ? values => mutate('updateAnimation', {
    paragraphBuild: values.build === 'whole'||values.build==='lt' ? null : values.build,
    ...(values.paragraphStart || values.paragraphEnd ? {
      paragraphStart:Number(values.paragraphStart)-1,paragraphEnd:Number(values.paragraphEnd||values.paragraphStart)-1,
    }:selected.paragraphStart!==undefined?{paragraphStart:null,paragraphEnd:null}:{}),
    ...(values.build==='lt'?{textIntervalMs:Number(values.interval)}:typeof selected.textIntervalMs==='number'?{textIntervalMs:null}:{}),
  }) : undefined);
  const removal=animationRemoval(tools,slides,slide,pages,shapeIds,stop);
  const deletion = element('div', 'office-slide-insert-split');
  const scope = tools.action(['选择要删除的动画', 'Select animation to remove'], 'chevron-down', anchor => {
    tools.app.popups.menu(anchor, [...removal.options(anchor), ...allEffects.map((effect, index) => {
      const preset = animationPresets.find(([name]) => name === effect.preset);
      const objectName = targets.find(({ shape }) => shape.id === effect.targetShapeId)?.shape.name;
      return {
        label: (index + 1) + '. ' + stringValue(objectName || effect.targetShapeId) + ' · '
          + (preset ? tools.label(preset[1]) : stringValue(effect.effect ?? effect.preset ?? effect.id)),
        run: () => tools.app.act(() => tools.dispatch(mutate('removeAnimation', { animationId: stringValue(effect.id) }))),
      };
    })]);
  }, { disabled: !removal.enabled, compact: true });
  scope.setAttribute('aria-haspopup', 'menu');
  deletion.append(tools.primary(tools.command(['删除动画', 'Remove animation'], 'trash-2', remove)), scope);
  return [
    tools.group(['动画效果', 'Animation effects'], strip, animationGallery(tools,slide,shapeId,width,height,preview,current,draw,
      target?.type==='shape'&&!!target.geometry&&!(object(target.geometry).preset==='rect'&&target.text),stringValue(target?.text)),play,cancel),
    tools.group(['计时', 'Timing'], start, tools.rows([
      slideNumber(tools, ['持续', 'Duration'], seconds, selected ? numeric(selected.durationMs) / 1000 : undefined,
        selected ? value => update({ durationMs: ms(value) }) : undefined),
    ], [
      slideNumber(tools, ['延迟', 'Delay'], seconds, selected ? numeric(selected.delayMs) / 1000 : undefined,
        selected ? value => update({ delayMs: ms(value) }) : undefined),
    ])),
    tools.group(['效果选项', 'Effect options'], tools.rows([details], [build]), animationDirection(tools,selected,update), deletion),
  ];
}
