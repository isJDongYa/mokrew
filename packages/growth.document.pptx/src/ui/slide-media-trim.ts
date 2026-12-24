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
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { numeric, object, type Fields } from '@mokrew/contracts/field-values';
import { type Caption } from '@mokrew/workbench/ui/values';

export function openSlideMediaTrim(tools: OfficeTools<SlideCommand>, anchor: HTMLElement, shape: Fields,
  prepare: (signal: AbortSignal) => Promise<{ media: HTMLMediaElement; src: string }>,
  original: HTMLMediaElement | undefined, save: (trim: NonNullable<SlideCommand['trim']>) => Promise<void>) {
  const label = (caption: Caption) => tools.label(caption);
  const panel = element('div', 'menu form-popover slide-trim-dialog');
  const title = label(shape.type === 'video' ? ['裁剪视频', 'Trim video'] : ['裁剪音频', 'Trim audio']);
  panel.setAttribute('aria-label', title);
  const controller = new AbortController();
  const { signal } = controller;
  const trim = object(shape.mediaTrim);
  const source = element('div', 'slide-trim-source');
  const status = element('p', 'muted', label(['正在读取媒体时长…', 'Reading duration…']));
  status.setAttribute('role', 'status');
  const error = element('div', 'form-popover-error');
  error.setAttribute('role', 'alert');
  const form = element('form');
  const timeline = element('div', 'slide-trim-timeline');
  const playhead = element('i');
  const readout = element('output');
  const duration = element('output');
  duration.setAttribute('aria-label', label(['时长（秒）', 'Duration (s)']));
  const fields = element('div', 'slide-trim-times');
  let media: HTMLMediaElement | undefined;
  let total = 0, start = 0, end = 0, frame = 0;
  let saving = false;
  const resume = original && !original.paused;
  if (resume) original.pause();
  const dismiss = () => tools.app.popups.close(true);
  const playLabel = label(['预览裁剪区间', 'Preview trim']);
  const play = button(playLabel, () => {
    if (!media) return;
    if (!media.paused) { media.pause(); return }
    media.currentTime = start / 1000;
    const player = media;
    tools.app.act(async () => {
      try { await player.play() }
      catch (cause) { if (!signal.aborted && !(cause instanceof DOMException && cause.name === 'AbortError')) throw cause }
    });
  }, undefined, 'flat-button');
  const apply = element('button', 'primary-button', label(['确定', 'OK']));
  apply.type = 'submit';
  const cancel = button(label(['取消', 'Cancel']), dismiss, undefined, 'flat-button');
  const actions = element('div', 'office-row form-popover-actions');
  actions.append(readout, play, cancel, apply);
  const controls = (left: boolean) => {
    const caption = label(left ? ['起点（秒）', 'Start (s)'] : ['终点（秒）', 'End (s)']);
    const slider = input(caption, '', 'range');
    slider.className = left ? 'trim-start' : 'trim-end';
    const precise = input(caption, '', 'number');
    precise.required = true;
    for (const control of [slider, precise]) {
      control.min = '0';
      control.step = '.001';
      control.disabled = true;
      control.addEventListener(control === slider ? 'input' : 'change', () => {
        const next = Math.round(control.valueAsNumber * 1000);
        if (Number.isFinite(next)) {
          if (left) start = Math.max(0, Math.min(end - 1, next));
          else end = Math.max(start + 1, Math.min(total, next));
        }
        media?.pause();
        if (media) media.currentTime = (left ? start : end) / 1000;
        refresh();
      });
    }
    timeline.append(slider);
    fields.append(field(caption, precise));
    return { slider, precise };
  };
  const first = controls(true), last = controls(false);
  const seconds = (value: number) => (value / 1000).toFixed(value % 10 ? 3 : 2);
  timeline.prepend(playhead);
  fields.append(fieldOutput());
  function fieldOutput() {
    const wrap = element('div', 'field');
    wrap.append(element('span', '', label(['时长（秒）', 'Duration (s)'])), duration);
    return wrap;
  }
  play.disabled = apply.disabled = true;
  function refresh() {
    for (const [pair, value] of [[first, start], [last, end]] as const) {
      for (const control of [pair.precise, pair.slider]) {
        control.max = String(total / 1000);
        control.disabled = saving;
        control.value = seconds(value);
      }
    }
    duration.value = seconds(end - start);
    timeline.style.setProperty('--start', 100 * start / total + '%');
    timeline.style.setProperty('--end', 100 * end / total + '%');
    play.disabled = apply.disabled = saving || start >= end;
    cancel.disabled = saving;
  }
  function tick() {
    if (!media || signal.aborted || !total) return;
    cancelAnimationFrame(frame);
    const ms = Math.round(media.currentTime * 1000);
    readout.value = seconds(ms) + ' / ' + seconds(total);
    playhead.style.left = Math.min(100, 100 * ms / total) + '%';
    if (media.paused) return;
    if (ms >= end) { media.pause(); media.currentTime = end / 1000 }
    else frame = requestAnimationFrame(tick);
  }
  form.addEventListener('submit', event => {
    event.preventDefault();
    if (apply.disabled || saving || !total) return;
    media?.pause();
    if (start === numeric(trim.startMs) && total - end === numeric(trim.endMs)) { dismiss(); return }
    saving = true;
    refresh();
    panel.setAttribute('aria-busy', 'true');
    tools.app.act(async () => {
      try {
        await save({ startMs: start, endMs: total - end });
        if (!signal.aborted) dismiss();
      } catch (cause) {
        error.textContent = String(cause);
        saving = false;
        refresh();
      } finally { panel.removeAttribute('aria-busy') }
    });
  });
  form.append(timeline, fields, error, actions);
  const name=typeof shape.name==='string' ? shape.name : '';
  panel.append(element('h3', '', name ? title+' · '+name : title), source, status, form);
  tools.app.popups.dialog(anchor.getBoundingClientRect(), panel, () => {
    controller.abort();
    cancelAnimationFrame(frame);
    if (media) { media.pause(); media.removeAttribute('src'); media.load() }
    if (!saving && resume && original?.isConnected) void original.play().catch(() => {});
  });
  const failed = () => {
    if (signal.aborted) return;
    play.disabled = apply.disabled = true;
    status.textContent = label(['无法读取媒体时长，可使用精确偏移设置。', 'Duration unavailable. Use exact offsets instead.']);
  };
  void prepare(signal).then(prepared => {
    if (signal.aborted) return;
    media = prepared.media;
    media.className = '';
    media.preload = 'auto';
    media.loop = false;
    media.addEventListener('error', failed, { signal });
    media.addEventListener('loadedmetadata', () => {
      if (!media || !Number.isFinite(media.duration) || media.duration <= 0) { failed(); return }
      total = Math.round(media.duration * 1000);
      start = Math.min(total - 1, Math.max(0, numeric(trim.startMs)));
      end = Math.max(start + 1, total - numeric(trim.endMs));
      status.textContent = label(['原片时长 ', 'Source duration ']) + seconds(total) + label([' 秒', ' s']);
      media.currentTime = start / 1000;
      refresh();
      tick();
    }, { once: true, signal });
    media.addEventListener('play', () => { play.textContent = label(['暂停', 'Pause']); tick() }, { signal });
    media.addEventListener('pause', () => { play.textContent = playLabel; tick() }, { signal });
    media.addEventListener('timeupdate', tick, { signal });
    source.append(media);
    media.src = prepared.src;
  }, failed);
}
