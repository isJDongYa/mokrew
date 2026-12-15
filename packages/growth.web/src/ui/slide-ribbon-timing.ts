import { pptxTransitionDuration } from '@mokrew/document/drawing/pptx-transition';
import { element } from './dom.js';
import { slideTargets } from './slide-canvas-controls.js';
import { numeric, object, records, stringValue, type Caption, type Fields, type OfficeTools, type OfficeOption } from './office-ribbon.js';
import { animationPresets, animationStarts } from './slide-animation-pane.js';
import { slideCheck, slideNumber } from './slide-ribbon-fields.js';
import { supportedSlideEffect } from './slide-animation-playback.js';

const seconds: Caption = ['秒', 's'];
const ms = (seconds: number) => Math.round(seconds * 1000);

export function transitionClock(tools: OfficeTools, slideId: string, transition: Fields, type: string,
  patch: (values: Fields) => Fields, soundMenu: HTMLButtonElement) {
  const apply = (changes: Fields) => tools.app.act(() => tools.dispatch(patch(changes)));
  const automatic = transition.advanceAfterMs != null;
  const duration = type === 'none' && transition.durationMs == null ? 500 : pptxTransitionDuration(transition);
  return tools.group(['换片方式', 'Advance slide'],
    tools.rows([slideNumber(tools, ['切换时长', 'Transition duration'], seconds, duration / 1000,
      slideId && type !== 'none' ? value => apply({ durationMs: ms(value) }) : undefined)], [soundMenu]),
    tools.rows([slideCheck(tools, ['单击换页', 'Advance on click'], transition.advanceOnClick !== false,
      slideId ? advanceOnClick => apply({ advanceOnClick }) : undefined)], [
      slideCheck(tools, ['自动换页', 'Advance automatically'], automatic,
        slideId ? checked => apply({ advanceAfterMs: checked ? 0 : null }) : undefined),
      slideNumber(tools, ['间隔', 'After'], seconds, numeric(transition.advanceAfterMs) / 1000,
        slideId && automatic ? value => apply({ advanceAfterMs: ms(value) }) : undefined),
    ]));
}

export function animationRibbon(tools: OfficeTools, slide: Fields | undefined, shapeId: string,
  active: string | undefined, current: () => Fields, preview: (effect: Fields) => void, stop: () => void) {
  const allEffects = records(slide?.animations);
  const effects = allEffects.filter(item => shapeId && item.targetShapeId === shapeId);
  const selected = effects.find(item => item.id === active) ?? effects.at(-1);
  const mutate = (kind: string, options: Fields = {}) => ({
    kind: 'presentation.' + kind, slideId: slide?.id, animationId: selected?.id, ...options,
  });
  const update = (patch: Fields) => tools.app.act(() => tools.dispatch(mutate('updateAnimation', patch)));
  const remove = selected ? mutate('removeAnimation') : undefined;
  const entries: OfficeOption[] = [['', ['无', 'None']], ...animationPresets.slice(0, 10)];
  const icons = ['ban', 'sparkles', 'arrow-up', 'blend', 'blinds', 'arrow-up-from-line', 'box', 'move-up', 'chart-no-axes-column-increasing', 'diamond', 'circle-dot'];
  const strip = element('div', 'office-slide-effects slide-animation-strip');
  for (const [index, [preset, caption]] of entries.entries()) {
    const pressed = Boolean(shapeId) && (preset ? selected?.preset === preset : !selected);
    const action = tools.action(caption, icons[index]!, () => {
      if (!preset) {
        if (remove) tools.app.act(() => tools.dispatch(remove));
        return;
      }
      if (pressed && selected) { preview(selected); return }
      tools.app.act(async () => {
        await tools.dispatch({ kind: 'presentation.addAnimation', slideId: slide?.id, shapeId, preset,
          durationMs: preset === 'crawl-in' ? 2500 : 500, delayMs: 0, trigger: 'onClick' });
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
  if (!selected) start.options[0]!.text = '—';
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
    { id: 'build', label: ['文字构建', 'Text build'], value: stringValue(selected?.paragraphBuild ?? 'whole'), options: [
      ['whole', ['作为整个对象', 'As one object']], ['allAtOnce', ['同时显示段落', 'All paragraphs at once']], ['p', ['按段落', 'By paragraph']],
    ] },
  ], selected && hasText ? values => mutate('updateAnimation', { paragraphBuild: values.build === 'whole' ? null : values.build }) : undefined);
  const deletion = element('div', 'office-slide-insert-split');
  const scope = tools.action(['选择要删除的动画', 'Select animation to remove'], 'chevron-down', anchor => {
    tools.app.popups.menu(anchor, allEffects.map((effect, index) => {
      const preset = animationPresets.find(([name]) => name === effect.preset);
      const objectName = targets.find(({ shape }) => shape.id === effect.targetShapeId)?.shape.name;
      return {
        label: (index + 1) + '. ' + stringValue(objectName || effect.targetShapeId) + ' · '
          + (preset ? tools.label(preset[1]) : stringValue(effect.effect ?? effect.preset ?? effect.id)),
        run: () => tools.app.act(() => tools.dispatch(mutate('removeAnimation', { animationId: effect.id }))),
      };
    }));
  }, { disabled: !allEffects.length, compact: true });
  scope.setAttribute('aria-haspopup', 'menu');
  deletion.append(tools.primary(tools.command(['删除动画', 'Remove animation'], 'trash-2', remove)), scope);
  return [
    tools.group(['动画效果', 'Animation effects'], strip, play, cancel),
    tools.group(['计时', 'Timing'], start, tools.rows([
      slideNumber(tools, ['持续', 'Duration'], seconds, selected ? numeric(selected.durationMs) / 1000 : undefined,
        selected ? value => update({ durationMs: ms(value) }) : undefined),
    ], [
      slideNumber(tools, ['延迟', 'Delay'], seconds, selected ? numeric(selected.delayMs) / 1000 : undefined,
        selected ? value => update({ delayMs: ms(value) }) : undefined),
    ])),
    tools.group(['效果选项', 'Effect options'], tools.rows([details], [build]), deletion),
  ];
}
