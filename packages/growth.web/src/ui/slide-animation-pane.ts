import { button, element } from './dom.js';
import { numeric, OfficeTools, officeLabel, records, stringValue } from './office-ribbon.js';
import type { Caption, Fields, OfficeField, OfficeOption } from './office-ribbon.js';
import { slideTargets, trackPointer } from './slide-canvas-controls.js';
import { slideEffectDuration } from './slide-animation-playback.js';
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

function timeline(effects: Fields[]) {
  let previous = { start: 0, end: 0 };
  const interactive = new Map<unknown, typeof previous>();
  return effects.map(effect => {
    const delay = Math.max(0, numeric(effect.delayMs));
    const duration = Math.max(0, numeric(effect.durationMs ?? 500));
    const byShape = effect.trigger === 'shapeClick';
    const trigger = byShape ? effect.sequenceTrigger : effect.trigger;
    if (!byShape && ['onClick', 'clickEffect'].includes(stringValue(trigger))) previous = { start: 0, end: 0 };
    const last = byShape ? interactive.get(effect.triggerShapeId) ?? { start: 0, end: 0 } : previous;
    const offset = trigger === 'afterPrevious' || trigger === 'afterEffect' ? last.end
      : trigger === 'withPrevious' || trigger === 'withEffect' ? last.start : 0;
    const start = (Number.isFinite(offset) ? offset : last.start) + delay;
    const stop = start + slideEffectDuration(effect);
    if (byShape) interactive.set(effect.triggerShapeId, { start, end: stop });
    else if (effect.trigger !== 'mediaBookmark') previous = { start, end: stop };
    return { start, delay, duration };
  });
}

export function mountSlideAnimationMarkers(app: Workbench, node: HTMLElement, effects: readonly { id: string; order: number }[],
  activate: (id: string) => void): void {
  const markers = element('div', 'office-slide-animation-markers');
  for (const effect of effects) {
    const number = String(effect.order);
    const marker = button(officeLabel(app, ['动画 ' + number, 'Animation ' + number]), event => {
      event.stopPropagation();
      activate(effect.id);
    }, undefined, 'icon-button office-slide-animation-marker');
    marker.replaceChildren(number);
    marker.dataset.slideAnimationMarker = effect.id;
    markers.append(marker);
  }
  if (markers.childElementCount) node.append(markers);
}

export function mountSlideAnimationPane(app: Workbench, parent: HTMLElement, slide: Fields,
  preview: (effect: Fields) => void, dispatch: (command: Fields) => Promise<void>,
  options: { signal: AbortSignal; active?: string; select: (effect: Fields) => void }): void {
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
  const timings = timeline(effects);
  const scale = Math.max(1_000, Math.ceil(Math.max(...timings.map(item => item.start + item.duration)) * 1.2 / 500) * 500);
  const ruler = element('div', 'office-slide-animation-ruler');
  ruler.setAttribute('aria-hidden', 'true');
  for (const time of [0, scale / 2, scale]) ruler.append(element('span', '', (time / 1000) + ' s'));
  parent.append(ruler);
  const setFocus = (id: string) => {
    for (const row of parent.querySelectorAll<HTMLElement>('[data-slide-animation]')) {
      row.classList.toggle('slide-animation-current', row.dataset.slideAnimation === id);
    }
  };
  for (const [index, effect] of effects.entries()) {
    const id = stringValue(effect.id);
    const name = animationPresets.find(([preset]) => preset === effect.preset)?.[1];
    const target = shapes.find(shape => shape.id === effect.targetShapeId);
    const title = (index + 1) + ' · ' + (name ? tools.label(name) : stringValue(effect.preset)) + ' · '
      + stringValue(target?.name || target?.text || effect.targetShapeId);
    const row = element('section', 'office-property slide-animation-row');
    row.dataset.slideAnimation = id;
    row.classList.toggle('slide-animation-current', options.active === id);
    const heading = element('div', 'office-slide-animation-heading');
    const select = button(title, () => { setFocus(id); options.select(effect) }, undefined, 'office-slide-animation-name');
    const grip = button(tools.label(['拖动调整动画顺序', 'Drag to reorder animation']), () => {}, 'grip-vertical', 'office-slide-animation-grip');
    grip.disabled = effects.length < 2;
    heading.append(grip, select);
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
    const rail = element('div', 'office-slide-animation-track');
    const bar = element('div', 'office-slide-animation-bar');
    const timing = timings[index]!;
    const timeLabel = element('span', 'office-slide-animation-time');
    const place = (delay: number, duration: number) => {
      bar.style.left = Math.min(99, (timing.start - timing.delay + delay) / scale * 100) + '%';
      bar.style.width = Math.min(100 - parseFloat(bar.style.left), duration / scale * 100) + '%';
      timeLabel.textContent = (delay / 1000) + ' s · ' + (duration / 1000) + ' s';
    };
    place(timing.delay, timing.duration);

    if (effect.trigger !== 'mediaBookmark') {
      const dragTiming = (duration: boolean) => {
        const key = duration ? 'durationMs' : 'delayMs';
        const label = tools.label(duration ? ['拖动调整持续时间', 'Drag to adjust duration']
          : ['拖动调整延迟', 'Drag to adjust delay']);
        const control = button(label, () => {}, undefined, 'icon-button office-slide-animation-time-handle');
        control.replaceChildren();
        control.title = label;
        control.dataset.animationTiming = duration ? 'duration' : 'delay';
        const value = duration ? timing.duration : timing.delay;
        const apply = (next: number) => {
          if (next === value || !row.isConnected) return;
          app.act(() => dispatch(command('presentation.updateAnimation', { [key]: next })));
        };
        control.addEventListener('pointerdown', start => {
          if (start.button !== 0) return;
          start.preventDefault();
          const rect = rail.getBoundingClientRect();
          if (!rect.width) return;
          const adjusted = (event: PointerEvent) => {
            const delta = (event.clientX - start.clientX) * scale / rect.width;
            return Math.round(Math.max(0, Math.min(2_147_483_647, value + delta)));
          };
          trackPointer(start, options.signal, event => {
            const next = adjusted(event);
            place(duration ? timing.delay : next, duration ? next : timing.duration);
          }, event => {
            place(timing.delay, timing.duration);
            if (event) apply(adjusted(event));
          });
        });
        control.addEventListener('keydown', event => {
          const step = Number(event.key === 'ArrowRight') - Number(event.key === 'ArrowLeft');
          if (!step) return;
          event.preventDefault();
          apply(Math.max(0, value + step * (event.shiftKey ? 100 : 10)));
        });
        return control;
      };
      bar.append(dragTiming(false), dragTiming(true));
    }
    rail.append(bar);
    row.append(heading, rail, timeLabel, toolbar);
    parent.append(row);

    grip.addEventListener('pointerdown', start => {
      if (start.button !== 0) return;
      start.preventDefault();
      let moved = false;
      let drop: number | undefined;
      const rows = [...parent.querySelectorAll<HTMLElement>('[data-slide-animation]')];
      const clear = () => {
        for (const candidate of rows) delete candidate.dataset.animationDrop;
      };
      function destination(event: PointerEvent) {
        const pane = parent.getBoundingClientRect();
        if (event.clientX < pane.left || event.clientX > pane.right) return;
        const candidate = document.elementFromPoint(event.clientX, event.clientY)?.closest<HTMLElement>('[data-slide-animation]');
        const at = candidate ? rows.indexOf(candidate) : -1;
        if (at < 0 || at === index || !candidate) return;
        const bounds = candidate.getBoundingClientRect();
        const after = event.clientY > bounds.top + bounds.height / 2;
        candidate.dataset.animationDrop = after ? 'after' : 'before';
        const before = at + Number(after);
        return before - Number(index < before);
      }
      trackPointer(start, options.signal, event => {
        if (!moved && Math.abs(event.clientY - start.clientY) < 4) return;
        moved = true;
        clear();
        drop = destination(event);
      }, event => {
        if (event && moved) drop = destination(event);
        clear();
        if (event && drop !== undefined && drop !== index && row.isConnected) {
          app.act(() => dispatch(command('presentation.moveAnimation', { position: drop })));
        }
      });
    });
    grip.addEventListener('keydown', event => {
      const shift = Number(event.key === 'ArrowDown') - Number(event.key === 'ArrowUp');
      if (!shift) return;
      event.preventDefault();
      const position = index + shift;
      if (position >= 0 && position < effects.length) app.act(() => dispatch(command('presentation.moveAnimation', { position })));
    });
  }
}
