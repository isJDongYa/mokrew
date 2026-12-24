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
import { pptxEffectPreset,pptxEffectPresets } from '@mokrew/pptx-shared/pptx-timeline';
import { button, element } from '@mokrew/workbench/ui/elements';
import { itemAt, numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeField, OfficeOption } from '@mokrew/document/ui/office-ribbon';
import { slideTargets } from './slide-canvas-controls.js';
import { trackPointer } from '@mokrew/workbench/ui/pointer-gesture';
import { slideGestureReadout } from './slide-canvas-coordinates.js';
import { slideAnimationMediaBookmark, slideAnimationTimeline, supportedSlideEffect } from './slide-animation-playback.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const pinned: readonly OfficeOption[] = [
  ['appear', ['出现', 'Appear']], ['fly-in', ['飞入', 'Fly in']], ['fade', ['淡入', 'Fade in']],
  ['blinds', ['百叶窗', 'Blinds']], ['wipe', ['擦除', 'Wipe']], ['box', ['盒状', 'Box']],
  ['crawl-in', ['缓慢进入', 'Crawl in']], ['strips', ['阶梯状', 'Strips']], ['diamond', ['菱形', 'Diamond']],
  ['wheel', ['轮子', 'Wheel']], ['change-fill-color', ['更改填充颜色', 'Change fill color']],
  ['fade-out', ['淡出', 'Fade out']], ['motion-path', ['动作路径', 'Motion path']],
];
export const effectCaption=(entry:typeof pptxEffectPresets[number]):Caption=>[entry.label,
  entry.key.split('-').join(' ').replace(/^./u,c=>c.toUpperCase())];
export const animationPresets: readonly OfficeOption[]=[...pinned,['count-up',['动态数字','Count up']],...pptxEffectPresets
  .filter(entry=>!pinned.some(([id])=>id===entry.key))
  .map(entry=>[entry.key,[
    entry.label+(entry.presetClass==='exit'?' · 退出':entry.presetClass==='entr'?' · 进入':''),
    effectCaption(entry)[1],
  ]] as const)];
export const animationStarts: readonly OfficeOption[] = [
  ['onClick', ['单击时', 'On click']], ['withPrevious', ['与上一动画同时', 'With previous']],
  ['afterPrevious', ['上一动画之后', 'After previous']],
];
const recent=new WeakMap<Workbench,string[]>();
export function rememberAnimation(app:Workbench,preset:string) {
  recent.set(app,[preset,...(recent.get(app)??[]).filter(value=>value!==preset)].slice(0,6));
}
export const recentAnimationKeys=(app:Workbench):readonly string[]=>recent.get(app)??[];
export function recentAnimations(app:Workbench) {
  return (recent.get(app)??[]).flatMap(key=>animationPresets.filter(([preset])=>preset===key));
}
const directions:readonly OfficeOption[]=[
  ['4',['自底部','From bottom']],['8',['自左侧','From left']],['2',['自右侧','From right']],['1',['自顶部','From top']],
  ['12',['自左下部','From bottom left']],['6',['自右下部','From bottom right']],
  ['9',['自左上部','From top left']],['3',['自右上部','From top right']],
];
const speeds:readonly OfficeOption[]=[
  ['20000',['极度慢 · 20 秒','Extremely slow · 20 s']],['5000',['非常慢 · 5 秒','Very slow · 5 s']],
  ['3000',['慢速 · 3 秒','Slow · 3 s']],['2000',['中速 · 2 秒','Medium · 2 s']],
  ['1000',['快速 · 1 秒','Fast · 1 s']],['500',['非常快 · 0.5 秒','Very fast · 0.5 s']],
];
export function animationDirection(tools:OfficeTools<SlideCommand>,effect:Fields|undefined,change:(patch:Fields)=>void) {
  if (!effect||!['fly-in','crawl-in','fly-out','crawl-out'].includes(String(effect.preset))) return;
  const out=effect.presetClass==='exit';
  return tools.select(out?['飞出方向','Exit direction']:['飞入方向','Entrance direction'],String(effect.presetSubtype),
    out?directions.map(([id,[zh,en]])=>[id,[zh.replace('自','向'),en.replace('From','To')]] as const):directions,
    value=>change({presetSubtype:Number(value)}));
}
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
  preview: (effect?: Fields) => void, dispatch: (command: SlideCommand) => Promise<void>,
  options: { signal: AbortSignal; active?: string; select: (effect: Fields) => void; stopPreview: () => void; objects:()=>void }): void {
  const tools = new OfficeTools<SlideCommand>(app, dispatch);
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
  playback.append(playAll, stop,button(tools.label(['选择窗格','Selection pane']),options.objects,'list-tree'));
  parent.append(playback);
  const triggerOptions: OfficeOption[] = [['', ['使用开始方式', 'Use start setting']], ...shapes.map(shape => {
    const id = stringValue(shape.id);
    const name = stringValue(shape.name || shape.text || id);
    return [id, [name, name]] as const;
  })];
  const field = (id: string, label: Caption, value: unknown, type = 'text', options?: readonly OfficeOption[]): OfficeField =>
    ({ id, label, value: stringValue(value), type, ...(options ? { options } : {}) });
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
      const view = itemAt(bars, index);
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
    if (effect.preset === 'motion-path' || effect.bounceEnd !== undefined || effect.presetBounceEnd !== undefined) {
      fields.push(field('bounceEnd',['末尾弹跳（%）','Bounce end (%)'],effect.bounceEnd ?? '', 'number'),
        field('presetBounceEnd',['弹跳预设（%）','Bounce preset (%)'],effect.presetBounceEnd ?? '', 'number'));
    }
    if (effect.preset === 'motion-path') fields.push(field('path', ['路径坐标', 'Path coordinates'], effect.motionPath ?? defaultPath));
    if (pptxEffectPreset(effect.preset)?.colorAttribute) fields.push(field('color', ['目标颜色', 'Target color'], effect.color ?? defaultColor, 'color'));
    if (records(target?.paragraphs).length || records(object(target?.textBody).paragraphs).length) {
      fields.push(field('build', ['文字构建', 'Text build'], effect.paragraphBuild ?? 'whole', 'text', [
        ['whole', ['作为整个对象', 'As one object']], ['allAtOnce', ['同时显示段落', 'All paragraphs at once']], ['p', ['按段落', 'By paragraph']],
      ]));
    }
    fields.push(field('reverse', ['自动反向', 'Auto-reverse'], effect.autoReverse ? 'yes' : 'no', 'text', [
      ['no', ['否', 'No']], ['yes', ['是', 'Yes']],
    ]));
    const command = (kind: string, values: SlidePatch = {}): SlideCommand => ({ kind, slideId: stringValue(slide.id), animationId: id, ...values });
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
        const timing: SlidePatch = {
          ...(byBookmark || trigger === effect.trigger && (values.target || undefined) === effect.triggerShapeId ? {}
            : { trigger, triggerShapeId: values.target || null }),
          delayMs: Number(values.delay), durationMs: Number(values.duration),
          ...(repeatTimes === (effect.repeatTimes ?? 1) ? {} : { repeatTimes }),
          ...((values.reverse === 'yes') === !!effect.autoReverse ? {} : { autoReverse: values.reverse === 'yes' }),
          ...(accelerate === numeric(effect.accelerate) ? {} : { accelerate }),
          ...(decelerate === numeric(effect.decelerate) ? {} : { decelerate }),
        };
        for (const key of ['bounceEnd','presetBounceEnd'] as const) {
          const value=values[key];
          if (value===undefined) continue;
          const next=value.trim()===''?null:Number(value);
          if (next!==(effect[key]??null)) timing[key]=next;
        }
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
    toolbar.querySelectorAll('button')[1]?.setAttribute('data-animation-options','');
    const rail = element('div', 'office-slide-animation-track');
    const bar = element('div', 'office-slide-animation-bar');
    const timing = itemAt(timings, index);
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
    const update=(patch:Fields)=>app.act(()=>dispatch(command('presentation.updateAnimation',patch)));
    const active=options.active===id;
    const parameters=element('div','office-slide-anim-parameters');
    if(active) {
      const presets=tools.select(['更改效果','Change effect'],stringValue(effect.preset),animationPresets,
        animationPresets.some(([value])=>value===effect.preset)?preset=>app.act(async()=>{
          await dispatch(command('presentation.updateAnimation',{preset}));
          rememberAnimation(app,preset);
        }):undefined);
      const remembered=recentAnimations(app);
      if(remembered.length) {
        const group=element('optgroup');
        group.label=tools.label(['最近使用','Recently used']);
        for(const [key,label] of remembered) group.append(new Option(tools.label(label),key));
        presets.prepend(group);
        presets.value=stringValue(effect.preset);
      }
      const speed=tools.select(['速度','Speed'],String(effect.durationMs),speeds,value=>update({durationMs:Number(value)}));
      if(!speeds.some(([key])=>key===speed.value))itemAt(speed.options, 0).text=String(numeric(effect.durationMs)/1000)+' s';
      parameters.append(presets,speed);
      const direction=animationDirection(tools,effect,update);
      if(direction)parameters.append(direction);
      if(!byBookmark&&!effect.triggerShapeId)parameters.append(tools.select(['开始','Start'],startKey,animationStarts,trigger=>update({trigger})));
    }
    row.append(heading, startLabel);
    if(parameters.childElementCount)row.append(parameters);
    row.append(rail,timeLabel,toolbar);
    row.addEventListener('contextmenu',event=>{
      event.preventDefault();
      event.stopPropagation();
      const items=animationStarts.map(([trigger,caption])=>({
        label:tools.label(caption),checked:startKey===trigger,disabled:byBookmark||!!effect.triggerShapeId,
        run:()=>{if(startKey!==trigger)update({trigger})},
      }));
      app.popups.menu(new DOMRect(event.clientX,event.clientY,0,0),[
        ...items,
        {label:tools.label(['效果选项','Effect options']),separated:true,
          run:()=>toolbar.querySelector<HTMLButtonElement>('[data-animation-options]')?.click()},
        {label:tools.label(['计时','Timing']),run:()=>app.form(row,[
          {id:'delay',label:tools.label(['延迟（秒）','Delay (s)']),type:'number',step:'0.001',value:String(numeric(effect.delayMs)/1000)},
          {id:'duration',label:tools.label(['持续（秒）','Duration (s)']),type:'number',step:'0.001',value:String(numeric(effect.durationMs)/1000)},
        ],values=>dispatch(command('presentation.updateAnimation',{delayMs:Math.round(Number(values.delay)*1000),
          durationMs:Math.round(Number(values.duration)*1000)})),undefined,undefined,{label:tools.label(['计时','Timing'])})},
        {label:tools.label(['显示高级日程表','Show advanced timeline']),checked:!rail.hidden,
          run:()=>{
            const hide=!rail.hidden;
            for (const entry of parent.querySelectorAll<HTMLElement>('.office-slide-animation-track,.office-slide-animation-time,.office-slide-animation-ruler'))entry.hidden=hide;
          }},
        {label:tools.label(['删除','Remove']),separated:true,danger:true,run:()=>app.act(()=>dispatch(command('presentation.removeAnimation')))},
      ]);
    },{signal:options.signal});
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
