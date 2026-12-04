import { element } from './dom.js';
import { OfficeTools, records, stringValue } from './office-ribbon.js';
import type { Caption, Fields, OfficeField, OfficeOption } from './office-ribbon.js';
import { slideTargets } from './slide-canvas-controls.js';
import type { Workbench } from './web.js';

export const animationPresets: readonly OfficeOption[] = [
  ['appear', ['出现', 'Appear']], ['fade', ['淡入', 'Fade in']], ['change-fill-color', ['更改填充颜色', 'Change fill color']],
  ['fade-out', ['淡出', 'Fade out']], ['motion-path', ['动作路径', 'Motion path']],
];
export const animationStarts: readonly OfficeOption[] = [
  ['onClick', ['单击时', 'On click']], ['withPrevious', ['与上一动画同时', 'With previous']],
  ['afterPrevious', ['上一动画之后', 'After previous']],
];
const defaultPath = 'M 0 0 L 0.25 0 E';
const defaultColor = '#D97634';

export function mountSlideAnimationPane(app: Workbench, parent: HTMLElement, slide: Fields,
  preview: (effect: Fields) => void, dispatch: (command: Fields) => Promise<void>): void {
  const tools = new OfficeTools(app, dispatch);
  const effects = records(slide.animations);
  if (!effects.length) {
    parent.append(element('p', 'muted', tools.label(['本页没有对象动画', 'No object animations on this slide'])));
    return;
  }
  const shapes = slideTargets(records(slide.elements)).map(row => row.shape);
  const triggerOptions: OfficeOption[] = [['', ['使用开始方式', 'Use start setting']], ...shapes.map(shape => {
    const id = stringValue(shape.id);
    const name = stringValue(shape.name || shape.text || id);
    return [id, [name, name]] as const;
  })];
  const field = (id: string, label: Caption, value: unknown, type = 'text', options?: readonly OfficeOption[]): OfficeField =>
    ({ id, label, value: stringValue(value), type, options });
  for (const [index, effect] of effects.entries()) {
    const id = stringValue(effect.id);
    const name = animationPresets.find(([preset]) => preset === effect.preset)?.[1];
    const target = shapes.find(shape => shape.id === effect.targetShapeId);
    const title = (index + 1) + ' · ' + (name ? tools.label(name) : stringValue(effect.preset)) + ' · '
      + stringValue(target?.name || target?.text || effect.targetShapeId);
    const row = element('section', 'office-property slide-animation-row');
    row.dataset.slideAnimation = id;
    const toolbar = element('div', 'office-row');
    const fields = [
      field('start', ['开始', 'Start'], effect.trigger === 'shapeClick' ? 'onClick' : effect.trigger, 'text', animationStarts),
      field('target', ['单击对象触发', 'Trigger on object click'], effect.triggerShapeId, 'text', triggerOptions),
      field('delay', ['延迟（毫秒）', 'Delay (ms)'], effect.delayMs ?? 0, 'number'),
      field('duration', ['持续（毫秒）', 'Duration (ms)'], effect.durationMs ?? 500, 'number'),
      field('repeat', ['重复次数', 'Repetitions'], effect.repeatTimes ?? 1, 'number'),
      field('accelerate', ['加速（%）', 'Accelerate (%)'], effect.accelerate ?? 0, 'number'),
      field('decelerate', ['减速（%）', 'Decelerate (%)'], effect.decelerate ?? 0, 'number'),
    ];
    if (effect.preset === 'motion-path') fields.push(field('path', ['路径坐标', 'Path coordinates'], effect.motionPath ?? defaultPath));
    if (effect.preset === 'change-fill-color') fields.push(field('color', ['目标颜色', 'Target color'], effect.color ?? defaultColor, 'color'));
    if (records(target?.paragraphs).length || records((target?.textBody as Fields | undefined)?.paragraphs).length) {
      fields.push(field('build', ['文字构建', 'Text build'], effect.paragraphBuild ?? 'whole', 'text', [
        ['whole', ['作为整个对象', 'As one object']], ['allAtOnce', ['同时显示段落', 'All paragraphs at once']], ['p', ['按段落', 'By paragraph']],
      ]));
    }
    const command = (kind: string, values: Fields = {}): Fields => ({ kind, slideId: slide.id, animationId: id, ...values });
    toolbar.append(
      tools.action(['预览动画', 'Preview animation'], 'play', () => preview(effect), { compact: true }),
      tools.form(['动画选项', 'Animation options'], 'sliders-horizontal', fields, effect.trigger === 'mediaBookmark' ? undefined : values => {
        const trigger = values.target ? 'shapeClick' : values.start;
        const timing: Fields = {
          ...(trigger === effect.trigger && (values.target || undefined) === effect.triggerShapeId ? {}
            : { trigger, triggerShapeId: values.target || null }),
          delayMs: Number(values.delay), durationMs: Number(values.duration),
          repeatTimes: Number(values.repeat), accelerate: Number(values.accelerate), decelerate: Number(values.decelerate),
        };
        if (values.path) timing.motionPath = values.path;
        if (values.color) timing.color = values.color;
        if (values.build && values.build !== (effect.paragraphBuild ?? 'whole')) timing.paragraphBuild = values.build === 'whole' ? null : values.build;
        return command('presentation.updateAnimation', timing);
      }),
      tools.command(['上移效果', 'Move effect up'], 'arrow-up', index > 0 ? command('presentation.moveAnimation', { position: index - 1 }) : undefined, { compact: true }),
      tools.command(['下移效果', 'Move effect down'], 'arrow-down', index + 1 < effects.length
        ? command('presentation.moveAnimation', { position: index + 1 }) : undefined, { compact: true }),
      tools.command(['移除效果', 'Remove effect'], 'trash-2', command('presentation.removeAnimation'), { compact: true }),
    );
    row.append(element('strong', '', title), toolbar);
    parent.append(row);
  }
}
