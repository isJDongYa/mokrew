import { button, element } from './dom.js';
import { numeric, object, OfficeTools, officeLabel, records, stringValue } from './office-ribbon.js';
import type { Caption, Fields, OfficeField, OfficeOption } from './office-ribbon.js';
import { slideTargets, trackPointer } from './slide-canvas-controls.js';
import { slideGestureReadout } from './slide-canvas-coordinates.js';
import { slideAnimationMediaBookmark, slideAnimationTimeline, supportedSlideEffect } from './slide-animation-playback.js';
import type { Workbench } from './web.js';

export const animationPresets: readonly OfficeOption[] = [
  ['appear', ['出现', 'Appear']], ['fly-in', ['飞入', 'Fly in']], ['fade', ['淡入', 'Fade in']],
  ['blinds', ['百叶窗', 'Blinds']], ['wipe', ['擦除', 'Wipe']], ['box', ['盒状', 'Box']],
  ['crawl-in', ['缓慢进入', 'Crawl in']], ['strips', ['阶梯状', 'Strips']], ['diamond', ['菱形', 'Diamond']],
  ['wheel', ['轮子', 'Wheel']], ['change-fill-color', ['更改填充颜色', 'Change fill color']],
  ['fade-out', ['淡出', 'Fade out']], ['motion-path', ['动作路径', 'Motion path']],
];
export const animationStarts: readonly OfficeOption[] = [
  ['onClick', ['单击时', 'On click']], ['withPrevious', ['与上一动画同时', 'With previous']],
  ['afterPrevious', ['上一动画之后', 'After previous']],
];
const defaultPath = 'M 0 0 L 0.25 0 E';
const defaultColor = '#D97634';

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
  preview: (effect?: Fields) => void, dispatch: (command: Fields) => Promise<void>,
  options: { signal: AbortSignal; active?: string; select: (effect: Fields) => void; stopPreview: () => void }): void {
  const tools = new OfficeTools(app, dispatch);
  const effects = records(slide.animations);
  if (!effects.length) {
    parent.append(element('p', 'muted', tools.label(['本页没有对象动画', 'No object animations on this slide'])));
    return;
  }
  const shapes = slideTargets(records(slide.elements)).map(row => row.shape);
  const byId = new Map(shapes.map(shape => [stringValue(shape.id), shape]));
  const canPreview = (effect: Fields) => supportedSlideEffect(effect)
    && (effect.trigger !== 'mediaBookmark' || Boolean(slideAnimationMediaBookmark(effect, byId)));
  const playback = element('div', 'office-row office-slide-animation-preview-controls');
  const playAll = button(tools.label(['预览本页动画', 'Preview slide animations']), () => preview(), 'play');
  playAll.dataset.slideAnimationPreview = '';
  playAll.disabled = !effects.some(canPreview);
  const stop = button(tools.label(['停止动画预览', 'Stop animation preview']), options.stopPreview, 'square');
  stop.dataset.slidePreviewStop = 'animation';
  stop.disabled = true;
  playback.append(playAll, stop);
  parent.append(playback);
  const triggerOptions: OfficeOption[] = [['', ['使用开始方式', 'Use start setting']], ...shapes.map(shape => {
    const id = stringValue(shape.id);
    const name = stringValue(shape.name || shape.text || id);
    return [id, [name, name]] as const;
  })];
  const field = (id: string, label: Caption, value: unknown, type = 'text', options?: readonly OfficeOption[]): OfficeField =>
    ({ id, label, value: stringValue(value), type, options });
  const timings = slideAnimationTimeline(effects);
  const readout = slideGestureReadout(parent);
  const ruler = element('div', 'office-slide-animation-ruler');
  ruler.setAttribute('aria-hidden', 'true');
  const ticks = Array.from({ length: 3 }, () => element('span'));
  ruler.append(...ticks);
  parent.append(ruler);
  const bars: { bar: HTMLElement; label: HTMLElement }[] = [];
  let scale = 1000;
  function paintTimeline(plan: ReturnType<typeof slideAnimationTimeline>): void {
    const extent = plan.reduce((maximum, item) => Math.max(maximum, Number.isFinite(item.end) ? item.end : item.start + item.duration), 0);
    scale = Math.max(1000, Math.ceil(extent * 1.25 / 500) * 500);
    for (const [index, tick] of ticks.entries()) tick.textContent = (index * scale / 2000) + ' s';
    for (const [index, { start, delay, duration }] of plan.entries()) {
      const view = bars[index]!;
      view.bar.style.insetInlineStart = (start / scale * 100) + '%';
      view.bar.style.width = (duration / scale * 100) + '%';
      const label = viewLabel({ delayMs: delay, durationMs: duration });
      view.label.textContent = label;
      view.bar.title = label;
    }
  }
  for (const [index, effect] of effects.entries()) {
    const id = stringValue(effect.id);
    const name = animationPresets.find(([preset]) => preset === effect.preset)?.[1];
    const target = byId.get(stringValue(effect.targetShapeId));
    const title = (index + 1) + ' · ' + (name ? tools.label(name) : stringValue(effect.preset)) + ' · '
      + stringValue(target?.name || target?.text || effect.targetShapeId);
    const row = element('section', 'office-property slide-animation-row');
    row.dataset.slideAnimation = id;
    row.classList.toggle('slide-animation-current', options.active === id);
    const heading = element('div', 'office-slide-animation-heading');
    const select = button(title, () => options.select(effect), undefined, 'office-slide-animation-name');
    select.dataset.animationControl = 'select';
    select.setAttribute('aria-pressed', String(options.active === id));
    const grip = button(tools.label(['拖动调整动画顺序', 'Drag to reorder animation']), () => {}, 'grip-vertical', 'office-slide-animation-grip');
    grip.dataset.animationControl = 'order';
    grip.disabled = effects.length < 2;
    heading.append(grip, select);
    const nativeTrigger = stringValue(effect.trigger);
    const byBookmark = nativeTrigger === 'mediaBookmark';
    const triggerShape = triggerOptions.find(([id]) => id && id === effect.triggerShapeId);
    const startKey = ({ clickEffect: 'onClick', withEffect: 'withPrevious', afterEffect: 'afterPrevious' })[nativeTrigger] ?? nativeTrigger;
    const startCaption = animationStarts.find(([id]) => id === startKey)?.[1];
    const startText = nativeTrigger === 'shapeClick' ? tools.label(['单击对象', 'On object click']) + ' · '
      + (triggerShape ? tools.label(triggerShape[1]) : stringValue(effect.triggerShapeId))
      : byBookmark ? tools.label(['媒体书签', 'Media bookmark']) + ' · ' + stringValue(object(effect.mediaBookmarkTrigger).bookmarkName)
      : startCaption ? tools.label(startCaption) : startKey;
    const startLabel = element('span', 'office-slide-animation-start', startText);
    const toolbar = element('div', 'office-row');
    const fields = [
      ...(byBookmark ? [] : [
        field('start', ['开始', 'Start'], effect.trigger === 'shapeClick' ? 'onClick' : effect.trigger, 'text', animationStarts),
        field('target', ['单击对象触发', 'Trigger on object click'], effect.triggerShapeId, 'text', triggerOptions),
      ]),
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
    fields.push(field('reverse', ['自动反向', 'Auto-reverse'], effect.autoReverse ? 'yes' : 'no', 'text', [
      ['no', ['否', 'No']], ['yes', ['是', 'Yes']],
    ]));
    const command = (kind: string, values: Fields = {}): Fields => ({ kind, slideId: slide.id, animationId: id, ...values });
    row.addEventListener('keydown', event => {
      if (event.defaultPrevented || event.isComposing || event.altKey || !(event.target instanceof Element)
        || event.target.closest('input,textarea,select,[contenteditable=true]')) return;
      const modifier = event.metaKey || event.ctrlKey;
      if (modifier && ['a','c','x','v'].includes(event.key.toLowerCase())) {
        event.preventDefault();
        event.stopPropagation();
      } else if (!modifier && !event.shiftKey && ['Delete','Backspace'].includes(event.key)) {
        event.preventDefault();
        event.stopPropagation();
        if (!event.repeat) app.act(() => dispatch(command('presentation.removeAnimation')));
      }
    }, { signal: options.signal });
    const play = tools.action(['预览动画', 'Preview animation'], 'play', () => preview(effect), {
      compact: true, pressed: false, disabled: !canPreview(effect),
    });
    play.dataset.slideAnimationPreview = id;
    play.dataset.animationControl = 'preview';
    toolbar.append(
      play,
      tools.form(['动画选项', 'Animation options'], 'sliders-horizontal', fields, values => {
        const trigger = values.target ? 'shapeClick' : values.start;
        const repeatTimes = Number(values.repeat);
        const accelerate = Number(values.accelerate);
        const decelerate = Number(values.decelerate);
        const timing: Fields = {
          ...(byBookmark || trigger === effect.trigger && (values.target || undefined) === effect.triggerShapeId ? {}
            : { trigger, triggerShapeId: values.target || null }),
          delayMs: Number(values.delay), durationMs: Number(values.duration),
          ...(repeatTimes === (effect.repeatTimes ?? 1) ? {} : { repeatTimes }),
          ...((values.reverse === 'yes') === !!effect.autoReverse ? {} : { autoReverse: values.reverse === 'yes' }),
          ...(accelerate === numeric(effect.accelerate) ? {} : { accelerate }),
          ...(decelerate === numeric(effect.decelerate) ? {} : { decelerate }),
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
    bars.push({ bar, label: timeLabel });

    if (effect.trigger !== 'mediaBookmark') {
      const dragTiming = (mode: 'delay' | 'duration' | 'move', caption: Caption) => {
        const label = tools.label(caption);
        const control = button(label, () => {}, undefined, 'icon-button office-slide-animation-time-handle');
        control.replaceChildren();
        control.title = label;
        control.dataset.animationTiming = mode;
        control.dataset.animationControl = mode;
        const adjusted = (delta: number) => {
          const clamp = (value: number, maximum = 2_147_483_647) => Math.round(Math.max(0, Math.min(maximum, value)));
          const end = timing.delay + timing.duration;
          if (mode === 'delay') {
            const delayMs = Math.max(end - 2_147_483_647,
              clamp(timing.delay + delta, Math.min(2_147_483_647, end - Math.min(1, timing.duration))));
            return { delayMs, durationMs: end - delayMs };
          }
          return mode === 'move' ? { delayMs: clamp(timing.delay + delta), durationMs: timing.duration }
            : { delayMs: timing.delay, durationMs: clamp(timing.duration + delta) };
        };
        const apply = (next: ReturnType<typeof adjusted>) => {
          if (next.delayMs === timing.delay && next.durationMs === timing.duration || !row.isConnected) return;
          app.act(() => dispatch(command('presentation.updateAnimation', {
            ...(next.delayMs !== timing.delay ? { delayMs: next.delayMs } : {}),
            ...(next.durationMs !== timing.duration ? { durationMs: next.durationMs } : {}),
          })));
        };
        control.addEventListener('pointerdown', start => {
          if (start.button !== 0) return;
          start.preventDefault();
          const rect = rail.getBoundingClientRect();
          if (!rect.width) return;
          const unit = scale / rect.width * (getComputedStyle(rail).direction === 'rtl' ? -1 : 1);
          control.focus({ preventScroll: true });
          if (start.isTrusted) control.setPointerCapture(start.pointerId);
          let moved = false;
          trackPointer(start, options.signal, (event, preview) => {
            const distance = event.clientX - start.clientX;
            if (!moved && Math.abs(distance) < 3) return;
            moved = true;
            preview(() => {
              const next = adjusted(distance * unit);
              paintTimeline(slideAnimationTimeline(effects.map(item => item === effect ? { ...item, ...next } : item)));
              readout.show(viewLabel(next), event);
            });
          }, event => {
            readout.remove();
            if (control.hasPointerCapture(start.pointerId)) control.releasePointerCapture(start.pointerId);
            if (!row.isConnected) return;
            paintTimeline(timings);
            if (event && (moved || Math.abs(event.clientX - start.clientX) >= 3)) {
              apply(adjusted((event.clientX - start.clientX) * unit));
            }
          });
        });
        control.addEventListener('keydown', event => {
          const step = Number(event.key === 'ArrowRight') - Number(event.key === 'ArrowLeft');
          if (!step) return;
          event.preventDefault();
          apply(adjusted(step * (event.shiftKey ? 100 : 10)));
        });
        return control;
      };
      bar.append(dragTiming('move', ['拖动调整动画起点', 'Drag to move animation']),
        dragTiming('delay', ['拖动调整延迟', 'Drag to adjust delay']),
        dragTiming('duration', ['拖动调整持续时间', 'Drag to adjust duration']));
    }
    rail.append(bar);
    row.append(heading, startLabel, rail, timeLabel, toolbar);
    parent.append(row);

    grip.addEventListener('pointerdown', start => {
      if (start.button !== 0) return;
      start.preventDefault();
      grip.focus({ preventScroll: true });
      let moved = false;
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
      trackPointer(start, options.signal, (event, preview) => {
        if (!moved && Math.abs(event.clientY - start.clientY) < 4) return;
        moved = true;
        preview(() => { clear(); destination(event) });
      }, event => {
        const drop = event && (moved || Math.abs(event.clientY - start.clientY) >= 4) ? destination(event) : undefined;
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
  paintTimeline(timings);
}

const viewLabel = ({ delayMs, durationMs }: { delayMs: number; durationMs: number }) =>
  (delayMs / 1000) + ' s · ' + (durationMs / 1000) + ' s';
