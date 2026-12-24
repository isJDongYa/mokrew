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
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Show = { dialog: HTMLDialogElement; close: () => void };
type Mode = 'screen' | 'show';

export function openSlideRecording(app: Workbench, mode: Mode, lifetime: AbortSignal, present: () => Show | undefined,
  save: (asset: Blob, filename: string) => void) {
  if (lifetime.aborted || document.querySelector('[data-slide-recording]')) return;
  const local = (label: Caption) => officeLabel(app, label);
  const live = mode === 'show';
  const title = local(live ? ['演讲实录', 'Record presentation'] : ['屏幕录制', 'Screen recording']);
  const dialog = element('dialog', 'office-slide-recording');
  dialog.setAttribute('aria-label', title);
  dialog.dataset.slideRecording = mode;
  const heading = element('strong', '', title);
  const hint = element('p', 'muted', local(live
    ? ['从当前页放映，只录制放映区域。结束放映后预览，不写入原稿。', 'Record the slide area from the current slide. Preview after the show without editing the presentation.']
    : ['选择屏幕后可预览并调整区域。确认开始前不会生成视频。', 'Choose a display to preview and crop. Video recording starts only after confirmation.']));
  const status = element('p', 'slide-recording-status');
  status.setAttribute('role', 'status');
  const camera = element('video');
  camera.autoplay = true;
  camera.playsInline = true;
  camera.muted = true;
  const preview = element('div', 'slide-recording-preview');
  const crop = element('span', 'slide-recording-crop');
  preview.append(camera, crop);
  preview.hidden = true;
  const bounds = element('div', 'slide-recording-bounds');
  bounds.hidden = true;
  const number = (label: Caption, value: number) => {
    const control = input(local(label), String(value), 'number');
    control.min = value ? '1' : '0';
    control.max = value ? '100' : '99';
    control.required = true;
    control.addEventListener('input', updateRegion);
    control.addEventListener('change', updateRegion);
    bounds.append(field(local(label), control));
    return control;
  };
  const x = number(['左（%）', 'Left (%)'], 0), y = number(['上（%）', 'Top (%)'], 0);
  const w = number(['宽（%）', 'Width (%)'], 100), h = number(['高（%）', 'Height (%)'], 100);
  const micLabel = local(['录制麦克风讲解', 'Include microphone']);
  const mic = input(micLabel, '', 'checkbox');
  const audio = field(micLabel, mic);
  const markLabel = local(['添加文字水印','Add text watermark']);
  const includeMark = input(markLabel,'','checkbox');
  const mark = input(local(['水印文字','Watermark text']),'Mokrew','text');
  mark.maxLength=64;
  mark.hidden=true;
  const watermark=element('div','office-row');
  watermark.append(field(markLabel,includeMark),mark);
  includeMark.onchange=()=>{mark.hidden=!includeMark.checked};
  const actions = element('div', 'office-row');
  const begin = textButton(local(['开始录制', 'Start recording']), () => { void start() }, 'circle', 'primary-button');
  const share = textButton(local(['选择屏幕与区域', 'Choose display and area']), () => { void choose() }, 'monitor');
  const stop = textButton(local(['停止录制', 'Stop recording']), finish, 'square');
  const cancel = button(app.tr('cancel'), discard);
  const download = textButton(local(['保存视频', 'Save video']), () => {
    if (file) { save(file, title + '-' + Date.now() + '.webm'); discard() }
  }, 'download', 'primary-button');
  const bar = element('div', 'office-slide-recording-bar');
  bar.dataset.slideRecording = mode;
  const time = element('output');
  bar.append(element('span', '', local(['正在录制', 'Recording'])), time, stop);
  begin.hidden = !live;
  share.hidden = live;
  download.hidden = true;
  actions.append(cancel, share, begin, download);
  dialog.append(heading, hint, preview, bounds, audio, watermark, status, actions);

  let inputStream: MediaStream | undefined, voice: MediaStream | undefined, output: MediaStream | undefined;
  let recorder: MediaRecorder | undefined;
  let show: Show | undefined;
  let frame = 0, timer = 0, url = '';
  let file: Blob | undefined;
  let cancelled = false, ending = false;
  const chunks: Blob[] = [];
  const stopTracks = (stream?: MediaStream) => stream?.getTracks().forEach(track => track.stop());

  function updateRegion() {
    const [left, top, width, height] = [x.valueAsNumber, y.valueAsNumber, w.valueAsNumber, h.valueAsNumber];
    const valid = [x, y, w, h].every(control => control.validity.valid) && left + width <= 100 && top + height <= 100;
    begin.disabled = !valid;
    status.textContent = valid ? '' : local(['录制区域超出屏幕，请调整。', 'The recording area exceeds the display.']);
    crop.style.cssText = 'left:' + left + '%;top:' + top + '%;width:' + width + '%;height:' + height + '%';
  }
  function release() {
    cancelAnimationFrame(frame);
    clearInterval(timer);
    stopTracks(inputStream);
    stopTracks(voice);
    stopTracks(output);
    inputStream = voice = output = undefined;
    camera.srcObject = null;
    bar.remove();
    if (show?.dialog.open) show.close();
    show = undefined;
  }
  function discard() {
    if (cancelled) return;
    cancelled = true;
    if (recorder?.state === 'recording') recorder.stop();
    release();
    dialog.close();
    dialog.remove();
    if (url) URL.revokeObjectURL(url);
    lifetime.removeEventListener('abort', discard);
  }
  function finish() {
    if (cancelled || ending) return;
    if (!recorder) { discard(); return }
    ending = true;
    if (recorder.state === 'inactive') { discard(); return }
    recorder.stop();
    release();
  }
  function error(reason: unknown) {
    if (cancelled) return;
    release();
    if (recorder) recorder.onstop = null;
    recorder = undefined;
    chunks.length = 0;
    ending = false;
    if (!dialog.open) dialog.showModal();
    status.textContent = local(reason instanceof DOMException && ['NotAllowedError','AbortError','NotReadableError'].includes(reason.name)
      ? ['未获授权、已取消或来源不可读。请检查系统的屏幕录制与麦克风权限。', 'Access denied, cancelled or unreadable. Check screen and microphone permissions.']
      : ['当前无法录制，请检查录制来源和系统权限。', 'Recording unavailable. Check the source and system permissions.']);
    preview.hidden = bounds.hidden = true;
    share.hidden = live;
    share.disabled = false;
    begin.hidden = !live;
    begin.disabled = false;
    watermark.hidden = audio.hidden = false;
  }
  async function choose() {
    share.disabled = begin.disabled = true;
    status.textContent = '';
    try {
      if (!navigator.mediaDevices?.getDisplayMedia || typeof MediaRecorder === 'undefined') throw new Error();
      if (live && !window.mokrew?.presentationRecording) throw new Error('Presentation capture requires the desktop app');
      await window.mokrew?.presentationRecording?.(mode);
      if (cancelled) return;
      const source = await navigator.mediaDevices.getDisplayMedia({ video: { frameRate: 30 }, audio: false });
      if (cancelled) { stopTracks(source); return }
      inputStream = source;
      camera.srcObject = source;
      await camera.play();
      if (cancelled) return;
      source.getVideoTracks()[0]?.addEventListener('ended', () => recorder ? finish() : discard(), { once: true });
      if (!live) {
        share.hidden = true;
        preview.hidden = bounds.hidden = begin.hidden = false;
        updateRegion();
      }
    } catch (e) { error(e) }
  }
  async function start() {
    begin.disabled = true;
    try {
      if (live) await choose();
      if (cancelled || !inputStream) return;
      if (mic.checked) {
        const sound = await navigator.mediaDevices.getUserMedia({ video: false, audio: true });
        if (cancelled) { stopTracks(sound); return }
        voice = sound;
      }
      const canvas = element('canvas');
      const ctx = canvas.getContext('2d', { alpha: false });
      if (!ctx) throw new Error();
      dialog.close();
      show = live ? present() : undefined;
      const stage = show?.dialog.querySelector<HTMLElement>('.office-slideshow-stage');
      if (live && !stage) throw new Error();
      const region = () => {
        const a = camera.videoWidth, b = camera.videoHeight;
        const r = stage?.getBoundingClientRect();
        return r ? [r.left * a / innerWidth, r.top * b / innerHeight, r.width * a / innerWidth, r.height * b / innerHeight] as const
          : [x.valueAsNumber * a / 100, y.valueAsNumber * b / 100, w.valueAsNumber * a / 100, h.valueAsNumber * b / 100] as const;
      };
      const [, , width, height] = region();
      const scale = Math.min(1, 1920 / width, 1080 / height);
      canvas.width = Math.max(2, Math.round(width * scale / 2) * 2);
      canvas.height = Math.max(2, Math.round(height * scale / 2) * 2);
      // Discard initialization frames. An idle shared screen may stop delivering
      // updates, so accept the decoded still frame after the initial paint.
      const caption=includeMark.checked?(mark.value.trim()||'Mokrew'):'';
      const firstFrame = camera.getVideoPlaybackQuality().totalVideoFrames;
      let started: number | undefined;
      const waiting = performance.now();
      // captureStream may enqueue its initial bitmap immediately. Subscribe
      // after rendering a decoded video frame, including any visible caption.
      const beginCapture = () => {
        output = canvas.captureStream(30);
        for (const track of voice?.getAudioTracks() ?? []) output.addTrack(track);
        recorder = new MediaRecorder(output, { mimeType: 'video/webm' });
        recorder.ondataavailable = event => { if (event.data.size) chunks.push(event.data) };
        recorder.onerror = () => error(new Error());
        recorder.onstop = () => {
          if (cancelled) return;
          release();
          if (!chunks.length) { error(new Error()); return }
          file = new Blob(chunks, { type: 'video/webm' });
          url = URL.createObjectURL(file);
          camera.autoplay = false;
          camera.controls = true;
          camera.src = url;
          camera.muted = false;
          preview.hidden = download.hidden = false;
          watermark.hidden = audio.hidden = bounds.hidden = begin.hidden = share.hidden = crop.hidden = true;
          hint.textContent = local(['预览录制。取消将放弃本次视频。', 'Preview recording. Cancel discards the video.']);
          status.textContent = (file.size / 1024).toFixed(1) + ' KB';
          dialog.showModal();
        };
        recorder.start(1000);
      };
      const render = () => {
        if (ending || cancelled) return;
        if (live && (!stage?.isConnected || !show?.dialog.open)) { finish(); return }
        const [left, top, width, height] = region();
        if (width > 0 && height > 0 && camera.readyState >= 2
          && (started !== undefined || (performance.now()-waiting>=180
            && (camera.getVideoPlaybackQuality().totalVideoFrames>firstFrame || !live)))) {
          ctx.drawImage(camera, left, top, width, height, 0, 0, canvas.width, canvas.height);
          if (caption) {
            const em=Math.max(12,Math.round(canvas.height/25));
            const pad=Math.ceil(em/2);
            ctx.save();
            ctx.font='600 '+em+'px sans-serif';
            const width=Math.max(1,Math.min(canvas.width*.7,Math.ceil(ctx.measureText(caption).width)));
            const x=canvas.width-pad*2-width, y=canvas.height-em*2;
            ctx.fillStyle='rgba(0,0,0,.62)';
            ctx.fillRect(x-pad,y-pad,width+pad*2,em+pad*2);
            ctx.textBaseline='middle';
            ctx.fillStyle='white';
            ctx.fillText(caption,x,y+em/2,width);
            ctx.restore();
          }
          if (started === undefined) {
            try { beginCapture() } catch (e) { error(e); return }
            started = performance.now();
          }
        } else if (started === undefined && performance.now() - waiting > 5000) {
          error(new Error('No video frames received'));
          return;
        }
        frame = requestAnimationFrame(render);
      };
      (show?.dialog.querySelector('.office-slideshow-controls') ?? document.body).append(bar);
      show?.dialog.addEventListener('close', finish, { once: true });
      time.value = '00:00';
      timer = window.setInterval(() => {
        if (started === undefined) return;
        const seconds = Math.floor((performance.now() - started) / 1000);
        time.value = String(Math.floor(seconds / 60)).padStart(2, '0') + ':' + String(seconds % 60).padStart(2, '0');
      }, 250);
      render();
    } catch (e) { error(e) }
  }
  lifetime.addEventListener('abort', discard, { once: true });
  dialog.oncancel = event => { event.preventDefault(); discard() };
  document.body.append(dialog);
  dialog.showModal();
}
