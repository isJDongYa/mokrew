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
import { shape as checkShape, finite, flag } from '@mokrew/contracts/response-checks';
import { element, button, icon } from '@mokrew/workbench/ui/elements';
import { omitUndefined, itemAt, object as obj, records as list, stringValue as text, numeric as number, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { pointerSurfaceDeactivated } from '@mokrew/workbench/ui/pointer-gesture';
import type { OfficeFile } from '@mokrew/document/ui/office-workbench';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { createSlideResources, type SlideAssetScope, type SlideResources } from './slide-resources.js';
import { createSlideEditorMediaControls, mountSlideMediaPlayback, slideMediaReady, type slideShowAudio, mountSlideFade } from './office-slide-media.js';
import { resumeSlideMedia, type SlideMediaPosition } from './slide-show-history.js';
import type { SlideShowSource } from './slide-show-source.js';

const isMediaPosition = checkShape<SlideMediaPosition>({ time: finite, paused: flag, rate: finite, volume: finite, muted: flag });

type PresentationMediaHost = SlideResources & {
  app: Workbench;
  documentRoot: HTMLElement;
  ribbon: HTMLElement;
  selection(): readonly string[];
  currentSlideSurface(): HTMLElement | null;
  navigate(index: number): void;
  chooseVideo(caption: Caption, anchor: HTMLElement, run: (file: OfficeFile) => Promise<void>): void;
};

export function createPresentationMedia(host: PresentationMediaHost) {
  const { app, documentRoot, ribbon, currentSlideSurface } = host;
  const local = (caption: Caption) => officeLabel(app, caption);
  const resources = createSlideResources(host, local);
  const slideMediaSelection = new WeakMap<HTMLElement, (selected: boolean) => void>();

  async function mountSlideMediaCaptions(media: HTMLVideoElement, shape: Fields, signal: AbortSignal, show?: SlideShowSource): Promise<void> {
    const tracks = list(shape.mediaCaptions).filter(caption => text(caption.resourceId));
    const sources = await Promise.allSettled(tracks.map(track => resources.media(text(track.resourceId), show)));
    if (signal.aborted) return;
    let hasDefault = false;
    for (const [index, source] of sources.entries()) {
      if (source.status !== 'fulfilled') continue;
      const track = element('track');
      track.kind = 'captions';
      track.label = text(tracks[index]?.label);
      track.srclang = text(tracks[index]?.language) || app.language;
      track.default = !hasDefault;
      hasDefault = true;
      track.src = source.value;
      media.append(track);
    }
  }

  function selectedMediaFrame() {
    const shapeIds = host.selection();
    return shapeIds.length === 1 ? currentSlideSurface()?.querySelector<HTMLElement>(
      '[data-slide-shape="' + CSS.escape(itemAt(shapeIds, 0)) + '"] > .office-slide-media-frame') : undefined;
  }

  function syncSlideMediaButton() {
    const button = ribbon.querySelector<HTMLButtonElement>('[data-slide-play-current]');
    if (!button) return;
    const frame = selectedMediaFrame();
    const player = frame?.querySelector<HTMLMediaElement>('video,audio');
    const playing = player && !player.paused && !player.ended;
    button.disabled = !frame || Boolean(frame.dataset.slideMediaStatus);
    button.setAttribute('aria-pressed', String(Boolean(playing)));
    const name = local(playing ? ['暂停', 'Pause'] : ['播放', 'Play']);
    button.setAttribute('aria-label', name);
    button.dataset.hint = name;
    const label = button.querySelector('.office-action-label');
    if (label) label.textContent = name;
  }

  function configureSlideMediaPlayer(media: HTMLMediaElement, playback: Fields): void {
    media.volume = typeof playback.volume === 'number' ? Math.min(1, Math.max(0, playback.volume / 100)) : .5;
    media.muted = Boolean(playback.muted);
  }

  async function prepareSlidePreviewMedia(shape: Fields, signal: AbortSignal): Promise<{ media: HTMLMediaElement; src: string }> {
    const media = element(shape.type === 'video' ? 'video' : 'audio', 'office-slide-media');
    const mimeType = text(shape.mimeType);
    if (/^(?:audio|video)\//u.test(mimeType) && !media.canPlayType(mimeType)) {
      throw new Error(local(['此媒体格式无法播放', 'Unsupported media format']));
    }
    const src = await resources.media(text(shape.resourceId));
    signal.throwIfAborted();
    if (media instanceof HTMLVideoElement) await mountSlideMediaCaptions(media, shape, signal);
    signal.throwIfAborted();
    configureSlideMediaPlayer(media, obj(shape.playback));
    return { media, src };
  }

  function slideMedia(shape: Fields, thumbnail: boolean, accessible: boolean, presenting: boolean, settings: Fields,
    work?: SlideAssetScope, viewLifetime?: AbortSignal, editorNode?: HTMLElement,
    showAudio?: ReturnType<typeof slideShowAudio>): HTMLElement {
    const resource = text(shape.resourceId);
    const linked = shape.type==='video' && !resource && /^file:\/\/\//iu.test(text(shape.externalSource)) ? text(shape.externalSource) : '';
    const localVideo = linked ? resources.linked(linked) : undefined;
    const poster = text(shape.posterResourceId);
    const video = shape.type === 'video';
    const region = element('div', 'office-slide-media-frame');
    const name = text(shape.name) || local(['幻灯片媒体', 'Slide media']);
    if (video && !poster && !shape.posterExternalSource) {
      region.dataset.posterStatus = 'missing';
      region.title = local(['缺少视频封面', 'Video poster unavailable']);
    }
    if (!resource && !localVideo && !shape.externalSource) {
      region.dataset.slideMediaSource = 'missing';
      region.title = [region.title, local(['缺少媒体源', 'Media source unavailable'])].filter(Boolean).join(' · ');
    }
    if (editorNode && !poster && !video) region.dataset.slideAudioEmpty='';
    const cover = poster ? (work ?? resources).picture(poster) : element('div', 'office-slide-thumbnail-media');
    if (cover instanceof HTMLImageElement) cover.alt = accessible ? name + ' · ' + local(['封面', 'Poster']) : '';
    else cover.append(icon(video ? 'video' : 'audio-lines'));
    region.append(cover);
    const playback = obj(shape.playback);
    if (presenting && settings.showNarration !== true && (shape.shapeNarration ?? playback.narration) === true) return region;
    const unavailable = (reason: 'missing-source' | 'unsupported-format' | 'decode-error', focus = false) => {
      if (region.dataset.slideMediaStatus === reason) return;
      region.dataset.slideMediaStatus = reason;
      const message = reason === 'unsupported-format' ? local(['此媒体格式无法播放', 'Unsupported media format'])
        : reason === 'decode-error' ? local(['媒体无法解码', 'Media could not be decoded'])
          : local(['缺少媒体源', 'Media source unavailable']);
      const status = element('div', 'office-slide-media-status');
      status.append(icon('file-warning'), element('span', '', message));
      if (accessible) {
        status.setAttribute('role', 'status');
        status.setAttribute('aria-label', name + ' · ' + message);
        status.tabIndex = -1;
      }
      region.replaceChildren(cover, status);
      if (editorNode) syncSlideMediaButton();
      if (focus && accessible) status.focus({ preventScroll: true });
    };
    if (!thumbnail && !resource && !localVideo) {
      unavailable('missing-source');
      if(linked && !presenting) {
        const caption:Caption=['选择链接视频','Locate linked video'];
        const locate=button(local(caption),()=>host.chooseVideo(caption,locate,async file=>{
          if(!region.isConnected || resources.signal.aborted)return;
          resources.link(file,linked);
          const replacement=slideMedia(shape,thumbnail,accessible,presenting,settings,work,viewLifetime,editorNode,showAudio);
          region.replaceWith(replacement);
          if(editorNode)slideMediaSelection.get(editorNode)?.(editorNode.classList.contains('office-active-object'));
          syncSlideMediaButton();
        }),undefined,'flat-button');
        locate.addEventListener('pointerdown',event=>event.stopPropagation());
        locate.addEventListener('click',event=>event.stopPropagation());
        region.querySelector('.office-slide-media-status')?.append(locate);
      }
    }
    else if (!thumbnail && (resource||localVideo)) {
      const revision = work?.playback?.source.signal ?? resources.signal;
      const span = number(playback.playAcrossSlides);
      const visible = work?.playback?.visible;
      const localScope = presenting && !video && showAudio && span > 1
        ? showAudio.mount(region,span,visible) : work?.signal ?? viewLifetime;
      const mounted = localScope ? AbortSignal.any([revision, localScope]) : revision;
      const mimeType = text(shape.mimeType);
      const playbackElement = video ? 'video' : 'audio';
      if (/^(?:audio|video)\//u.test(mimeType) && !element(playbackElement).canPlayType(mimeType)) {
        unavailable('unsupported-format');
        return region;
      }
      let editorMedia: HTMLMediaElement | undefined;
      let editorActivation: AbortController | undefined;
      let editorSelected = false;
      let playRequested = false;
      let restored: SlideMediaPosition | undefined;
      const volume = playback.muted ? 0 : typeof playback.volume === 'number' ? Math.min(1, Math.max(0, playback.volume / 100)) : .5;
      const editorControls = editorNode ? createSlideEditorMediaControls(app, name, volume, () => requestPlayback(true)) : undefined;
      if (editorControls) region.dataset.slideMediaEditor = '';

      function restorePoster(): void {
        editorActivation?.abort();
        editorActivation = undefined;
        editorMedia = undefined;
        playRequested = false;
        play.disabled = false;
        delete region.dataset.slideMediaStatus;
        editorControls?.reset();
        region.replaceChildren(cover, play);
        if (editorControls) region.append(editorControls.group);
      }
      function requestPlayback(startPlaying: boolean, automaticStart = false): void {
        if (mounted.aborted) return;
        if (editorMedia) {
          const media = editorMedia;
          if (startPlaying && media.paused) app.act(async () => {
            try { await media.play() }
            catch { if (editorMedia === media) unavailable('decode-error') }
          });
          else if (startPlaying) media.pause();
          return;
        }
        playRequested ||= startPlaying;
        if (play.disabled) return;
        const surface = region.closest<HTMLElement>('.slide-surface[data-document-page]');
        const owner = surface && documentRoot.contains(surface) ? surface : undefined;
        if (owner && owner !== currentSlideSurface()) host.navigate(Number(owner.dataset.documentPage));
        if (mounted.aborted || owner && owner !== currentSlideSurface()) return;
        const activation = owner ? new AbortController() : undefined;
        const lifetime = activation ? AbortSignal.any([mounted, activation.signal]) : mounted;
        if (editorControls) editorActivation = activation;
        owner?.addEventListener(pointerSurfaceDeactivated, () => {
          activation?.abort();
          restorePoster();
        }, { once: true, signal: lifetime });
        const moveFocus = accessible && !automaticStart;
        play.disabled = true;
        app.act(async () => {
          let sourceReady = false;
          try {
            const src = localVideo ?? await resources.media(resource, work?.playback?.source);
            if (lifetime.aborted || !region.isConnected) return;
            sourceReady = true;
            const media = element(playbackElement, 'office-slide-media');
            media.controls = !editorSelected && (!presenting || settings.showMediaControls !== false);
            media.setAttribute('aria-label', name);
            const decodeFailed = () => { if (!lifetime.aborted && region.isConnected) unavailable('decode-error', moveFocus) };
            media.addEventListener('error', decodeFailed, { once: true, signal: lifetime });
            if (media instanceof HTMLVideoElement) await mountSlideMediaCaptions(media, shape, lifetime, work?.playback?.source);
            if (lifetime.aborted || !region.isConnected) return;
            const trim = obj(shape.mediaTrim);
            configureSlideMediaPlayer(media, playback);
            if (presenting) {
              const events = { signal: lifetime };
              const node = region.closest<HTMLElement>('[data-presentation-shape]');
              const reset = () => {
                if (video && playback.fullScreen) node?.classList.remove('slide-media-maximized');
                if (playback.showWhenStopped === false) {
                  if (playback.autoplay) region.style.visibility='hidden';
                  else region.dataset.slideMediaIdle='';
                }
                if (playback.rewind && !lifetime.aborted) media.currentTime = number(trim.startMs) / 1000;
              };
              media.addEventListener('playing', () => {
                if (video || playback.showWhenStopped !== false) {
                  region.style.visibility = '';
                  delete region.dataset.slideMediaIdle;
                }
                if (video && playback.fullScreen) node?.classList.add('slide-media-maximized');
              }, events);
              media.addEventListener('ended', reset, events);
              media.addEventListener('slide-clip-finished', reset, events);
              if (video && playback.fullScreen) window.addEventListener('keydown', event => {
                if (event.key !== 'Escape' || !node?.classList.contains('slide-media-maximized')) return;
                event.preventDefault();
                event.stopImmediatePropagation();
                media.pause();
                node.classList.remove('slide-media-maximized');
              }, { ...events, capture: true });
            }
            if (presenting) region.dispatchEvent(new CustomEvent(slideMediaReady, { detail: { media, signal: lifetime } }));
            const range = omitUndefined({
              startMs: number(trim.startMs), endMs: number(trim.endMs), loop: Boolean(playback.loop),
              repeatTimes: typeof playback.repeatTimes === 'number' ? playback.repeatTimes : undefined,
              repeatDurationMs: typeof playback.repeatDurationMs === 'number' ? playback.repeatDurationMs : undefined,
            });
            mountSlideMediaPlayback(media, range, lifetime, decodeFailed);
            const fade = obj(shape.mediaFade);
            mountSlideFade(media,range,number(fade.inMs),number(fade.outMs),lifetime);
            if (editorControls) {
              media.preload = 'metadata';
              if (media instanceof HTMLVideoElement) media.addEventListener('loadeddata', () => {
                media.dataset.slideEditorMediaReady = '';
              }, { once: true, signal: lifetime });
            }
            media.src = src;
            if (editorControls) {
              editorMedia = media;
              editorControls.bind(media, range, lifetime);
              for (const event of ['play', 'pause', 'ended']) media.addEventListener(event, syncSlideMediaButton, { signal: lifetime });
              play.remove();
              region.insertBefore(media, editorControls.group);
            } else region.replaceChildren(media);
            if (moveFocus) media.focus();
            if (!accessible) media.tabIndex = -1;
            media.addEventListener('keydown', event => {
              if (!(event instanceof KeyboardEvent) || event.target !== media || event.key !== ' ') return;
              event.preventDefault();
              event.stopImmediatePropagation();
              if (event.repeat) return;
              if (media.paused) app.act(async () => {
                try { await media.play() }
                catch { decodeFailed() }
              });
              else media.pause();
            }, { capture: true, signal: lifetime });
            if (restored) {
              const saved = restored;
              media.addEventListener('loadedmetadata', () => {
                media.playbackRate = saved.rate;
                media.volume = saved.volume;
                media.muted = saved.muted;
                media.currentTime = saved.time;
                if (!saved.paused) void media.play().catch(decodeFailed);
              }, { once: true, signal: lifetime });
            } else if (playRequested) await media.play();
          } catch {
            if (!lifetime.aborted && region.isConnected) unavailable(sourceReady ? 'decode-error' : 'missing-source', moveFocus);
          } finally { if (!lifetime.aborted) play.disabled = false }
        });
      }
      const play = button(local(['播放媒体', 'Play media']), event => {
        event.stopPropagation();
        requestPlayback(true);
      }, 'play', 'office-slide-play');
      if (!accessible) {
        play.tabIndex = -1;
        play.addEventListener('pointerdown', event => event.preventDefault());
      }
      region.append(play);
      // A native media action covers the entire poster in the slide show.
      // Once the player replaces it, leave its controls and seeking alone.
      if (presenting && obj(obj(shape.clickAction).actionSetting).kind === 'media') {
        region.addEventListener('click', event => {
          if (!region.contains(play) || event.target instanceof Element && event.target.closest('button, audio, video, a')) return;
          event.preventDefault();
          event.stopPropagation();
          requestPlayback(true);
        }, { signal: mounted });
      }
      if (editorNode && editorControls) {
        region.append(editorControls.group);
        slideMediaSelection.set(editorNode, active => {
          if (editorSelected === active || mounted.aborted) return;
          editorSelected = active;
          editorControls.group.hidden = !active;
          if (!active) { restorePoster(); return }
          if (editorMedia) editorMedia.controls = false;
          requestPlayback(false);
        });
      }
      if (presenting) region.addEventListener(resumeSlideMedia, event => {
        if (!('detail' in event) || !isMediaPosition(event.detail)) return;
        restored = event.detail;
        requestPlayback(false, true);
      }, { signal: mounted, once: true });
      if (presenting && playback.showWhenStopped === false) {
        if (playback.autoplay) region.style.visibility='hidden';
        else region.dataset.slideMediaIdle='';
      }
      if (presenting && playback.autoplay === true) {
        const delay = Math.min(2_147_483_647, Math.max(0, number(playback.startDelayMs)));
        const schedule = () => {
          if (mounted.aborted) return;
          const start = window.setTimeout(() => {
            if (!mounted.aborted && !restored && play.isConnected) requestPlayback(true, true);
          }, delay);
          mounted.addEventListener('abort', () => window.clearTimeout(start), { once: true });
        };
        if (visible) void visible.then(schedule);
        else schedule();
      }
    }
    return region;
  }

  return {
    resources,
    render: slideMedia,
    preview: prepareSlidePreviewMedia,
    selectedFrame: selectedMediaFrame,
    syncButton: syncSlideMediaButton,
    activation: (node: HTMLElement) => slideMediaSelection.get(node),
  };
}
