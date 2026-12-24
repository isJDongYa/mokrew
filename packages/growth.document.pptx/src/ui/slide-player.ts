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
import { list as arrayOf, flag, optional, shape, finite } from '@mokrew/contracts/response-checks';
import type { SlideCommand } from './slide-command.js';
import { button, element, updateIconButton } from '@mokrew/workbench/ui/elements';
import { optionalField, isObject, itemAt, strings, isList, object as obj, records as list, numeric as number, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { type Caption } from '@mokrew/workbench/ui/values';
import type { SlideEditorCursor, SlideEditorHost } from './slide-editor-host.js';
import { exportOfficeObjectImage } from '@mokrew/document/ui/office-object-image';
import { pptxShowOrder } from '@mokrew/pptx-shared/pptx-show';
import { slideShowHistory, resumeSlideMedia } from './slide-show-history.js';
import type { SlideAudience } from './slide-presenter.js';
import type { SlideShowSource } from './slide-show-source.js';
import { pptxAdvanceClock, pptxCueStart } from '@mokrew/pptx-shared/pptx-timeline';
import { mountSlidePresenter } from './slide-presenter.js';
import { playSlideLaserRecording, showPens } from './slide-show-ink.js';
import { slideShowNavigation, slideShowPause } from './slide-show-navigation.js';
import { slideShowSource } from './slide-show-source.js';
import { showTimer } from './slide-show-timer.js';
import { mountSlideshowChrome } from './slide-show-controls.js';
import { observeSlideMediaBookmark, slideMediaReady, slideShowAudio } from './office-slide-media.js';
import { slideNotes } from './office-slides.js';
import { playSlideEffect, slideAnimationMediaBookmark, slideAnimationTargets, slideEffectDuration, supportedSlideEffect } from './slide-animation-playback.js';
import { waitForSlideBackgrounds } from './slide-background.js';
import { slideTargets } from './slide-canvas-controls.js';
import { mountSlideInk, slideInkCommand } from './slide-ink.js';
import { waitForSlideTextPaint } from './slide-text-paint.js';
import { playSlideTransition } from './slide-transition-player.js';

export type SlideRoute = 'beginning' | 'current' | string[];
export interface SlideShowOptions {
  audience?: SlideAudience;
  rehearsal?: boolean;
  recording?: boolean;
  restoreFocus?: () => void;
}

interface PlaybackFrame {
  signal: AbortSignal;
  visible: Promise<void>;
  action(action: Fields, node: HTMLElement, hover: boolean): void;
  audio: ReturnType<typeof slideShowAudio>;
}

interface PlaybackTools {
  local(label: Caption): string;
  prepare(): void;
  render(base: Fields, page: Fields, source: SlideShowSource, revision: number, playback?: PlaybackFrame):
    { surface: HTMLElement; ready(): Promise<number> };
  media(resource: string, source: SlideShowSource): Promise<string>;
  commit(commands: SlideCommand[]): Promise<void>;
  focusTarget(anchor?: HTMLElement, command?: string): HTMLElement | undefined;
  download(asset: Blob, filename: string): void;
}

export function slideShowPages(base: Fields, show: SlideRoute, index: number): Fields[] {
  return pptxShowOrder(list(base.slides), list(base.customShows), obj(obj(base.showProperties).selection), show, index);
}

export function slideDimensions(base: Fields, item: Fields) {
  const size = obj(base.slideSize);
  return { width: number(item.width ?? base.width ?? size.width) || 960,
    height: number(item.height ?? base.height ?? size.height) || 540 };
}

export function createSlidePlayer(deck: SlideEditorHost, cursor: SlideEditorCursor, tools: PlaybackTools) {
  const { app, scope, lifetime } = deck;
  const { host, ribbon } = deck.panes;
  const { local } = tools;
  let slideshow: { dialog: HTMLDialogElement; close(): void; syncSource(): void } | undefined;

  function present(show: SlideRoute, options: SlideShowOptions = {}): void {
    const sourceDocument = deck.document;
    if (lifetime.aborted || !sourceDocument) return;
    tools.prepare();
    const base = cursor.presentation;
    const all = list(base.slides);
    const settings = obj(base.showProperties);
    const slides = slideShowPages(base, show, cursor.slide);
    if (!slides.length) return;
    const kiosk = settings.mode === 'kiosk' && !options.rehearsal && !options.recording && !options.audience;
    let loop = !options.rehearsal && (kiosk || settings.loop === true);
    const useTimings = settings.useTimings !== false && !options.rehearsal;
    let current = show === 'current' ? Math.max(0, slides.indexOf(itemAt(all, cursor.slide))) : 0;
    const advanceClock = pptxAdvanceClock({now:()=>performance.now(),
      set:(callback,ms)=>window.setTimeout(callback,ms), clear:id=>window.clearTimeout(id)});
    let blank: '' | 'black' | 'white' = '';
    let hoveredShape: HTMLElement | undefined;
    const reducedMotion = window.matchMedia('(prefers-reduced-motion: reduce)').matches;
    slideshow?.close();
    const returnFocus = window.document.activeElement;
    // Navigating in a show can rebuild the ribbon before the dialog closes.
    // Retain a command identity only for this document's own ribbon.
    const sourceId = sourceDocument.id;
    const trigger = returnFocus instanceof HTMLElement && ribbon.contains(returnFocus) ? returnFocus : undefined;
    const triggerId = trigger?.dataset.popupCommandId ?? trigger?.dataset.officeCommandId;
    const dialog = element('dialog', 'office-slideshow');
    dialog.dataset.showMode = options.rehearsal ? 'rehearsal' : options.recording ? 'recording'
      : options.audience ? 'presenter' : text(settings.mode) || 'present';
    const version = text(deck.snapshot.snapshot);
    const showSource = slideShowSource(app, scope, version);
    const stage = element('div', 'office-slideshow-stage');
    const showRevision = sourceDocument.revision;
    stage.dataset.snapshot = version;
    stage.dataset.documentRevision = String(showRevision);
    stage.dataset.astRevision = String(deck.snapshot.revision);
    let preparing: AbortController | undefined;
    const thumbnail = (page: Fields) => {
      const { surface: node, ready } = tools.render(base, page, showSource, showRevision);
      void ready().catch(() => {});
      return node;
    };
    stage.tabIndex = -1;
    stage.setAttribute('role', 'region');
    stage.setAttribute('aria-label', local(['放映画面', 'Slideshow stage']));
    const viewport = element('div', 'office-slideshow-viewport');
    stage.append(viewport);
    const audience = options.audience;
    let presenter = audience ? mountSlidePresenter(app) : undefined;
    const allowsPresenter = !kiosk && !options.rehearsal && !options.recording;
    const focusTarget = () => presenter?.root ?? stage;
    const syncPresenter = () => {
      if (!presenter) return;
      const page=slides[current];
      if (!page) return;
      const next=canAdvance()?slides[nextSlide()]:undefined;
      presenter.root.tabIndex=-1;
      presenter.root.dataset.slideId=text(page.id);
      presenter.set(thumbnail(page),next ? thumbnail(next) : undefined,slideNotes(page));
    };
    const switchPresenter = (revealNotes:boolean) => {
      if (!allowsPresenter) return;
      if (!presenter) {
        presenter=mountSlidePresenter(app);
        dialog.classList.add('office-slide-presenter-dialog');
        stage.hidden=true;
        dialog.insertBefore(presenter.root,controls);
        syncPresenter();
      } else if (revealNotes) {
        const notes=presenter.root.querySelector<HTMLElement>('.office-presenter-notes');
        if (notes) notes.hidden=!notes.hidden;
      } else if (!audience) {
        presenter.dispose();
        presenter.root.remove();
        presenter=undefined;
        stage.hidden=false;
        dialog.classList.remove('office-slide-presenter-dialog');
      }
      focusTarget().focus({preventScroll:true});
    };
    const canKeepInk = !options.recording && !options.rehearsal && sourceDocument.mode === 'edit';
    let keepInk = canKeepInk && player.keepInk;
    const pens=showPens(stage,local,()=>text(slides[current]?.id),text(settings.penColor),refreshInk,text(settings.laserColor));
    let hideInk = false;
    let inkCanvas: ReturnType<typeof mountSlideInk> | undefined;
    let slideInkEvents: AbortController | undefined;
    let slidePlayback: AbortController | undefined;
    let presentedSurface: HTMLElement | undefined;
    let cancelTransition: (() => void) | undefined;
    if (presenter) dialog.classList.add('office-slide-presenter-dialog');
    const rehearsed = new Map<string, number>();
    let rehearsalSlide: string | undefined;
    let rehearsalEntered = 0;
    const recordRehearsed = () => {
      if (!options.rehearsal || !rehearsalSlide) return;
      rehearsed.set(rehearsalSlide, Math.max(1, Math.round(performance.now() - rehearsalEntered)));
    };
    const saveRehearsal = options.rehearsal ? button(local(['应用排练计时', 'Apply rehearsed timings']), () => {
      recordRehearsed();
      const commands = [...rehearsed].map(([slideId, advanceAfterMs]) => ({
        kind: 'presentation.setSlideTransition', slideId, patch: true, transition: { advanceAfterMs },
      }));
      app.act(async () => {
        await tools.commit(commands);
        if (dialog.open) closeShow();
      });
    }, 'timer') : undefined;
    const cueAudio = element('audio', 'office-slideshow-transition-audio');
    cueAudio.hidden = true;
    const actionAudio = element('audio','office-slideshow-action-audio');
    actionAudio.hidden = true;
    let actionRequest=0;
    const stopActionSound=()=>{
      ++actionRequest;
      actionAudio.pause();
      actionAudio.removeAttribute('src');
      actionAudio.load();
    };
    const playActionSound=(action:Fields)=>{
      const resource=text(obj(action.sound).resourceId);
      if(!resource&&!action.endSound)return;
      stopActionSound();
      if(!resource)return;
      const version=actionRequest;
      app.act(async()=>{
        try {
          const source=await tools.media(resource,showSource);
          if(version!==actionRequest||!dialog.open)return;
          actionAudio.src=source;
          await actionAudio.play();
        }catch(error){
          if(version===actionRequest&&dialog.open)throw error;
        }
      });
    };
    let cueRequest = 0;
    let loopingCue = false;
    const controls = element('div', 'office-slideshow-controls');
    const currentLabel = element('span');
    currentLabel.hidden = dialog.dataset.showMode === 'browse' && settings.showBrowseStatus === false;
    const hiddenLabel = element('span', 'muted', local(['隐藏幻灯片', 'Hidden slide']));
    hiddenLabel.setAttribute('role', 'status');
    hiddenLabel.hidden = true;
    const pagePicker = element('select', 'office-select');
    pagePicker.setAttribute('aria-label', local(['跳转幻灯片', 'Go to slide']));
    const fillPicker = () => pagePicker.replaceChildren(...slides.map((page, position) => new Option(
      String(all.indexOf(page) + 1) + ' · ' + text(page.name), String(position),
    )));
    fillPicker();
    pagePicker.addEventListener('change', () => jump(Number(pagePicker.value)));
    const previous = button(app.tr('previousPage'), back, 'chevron-left');
    const forward = button(app.tr('nextPage'), () => advance(), 'chevron-right');
    const black = button(local(['黑屏', 'Black screen']), () => setBlank(blank === 'black' ? '' : 'black'), 'square');
    const white = button(local(['白屏', 'White screen']), () => setBlank(blank === 'white' ? '' : 'white'), 'square');
    const pen = button(local(['放映墨迹笔', 'Slideshow pen']), () => pens.toggle('pen'), 'pen-line');
    const focus = button(local(['放映焦点工具', 'Slideshow pointer']), () => pens.toggle('focus'), 'scan-eye');
    const undoInk = button(local(['撤销墨迹', 'Undo ink']), () => changeInkHistory(false), 'undo-2');
    const redoInk = button(local(['重做墨迹', 'Redo ink']), () => changeInkHistory(true), 'redo-2');
    function syncInkHistory(): void {
      if (slideshow?.dialog === dialog) slideshow.syncSource();
      const id = text(slides[current]?.id);
      const active = dialog.ownerDocument.activeElement;
      undoInk.disabled = !pens.page(id).undo.length;
      redoInk.disabled = !pens.page(id).redo.length;
      if (active === undoInk && undoInk.disabled && !redoInk.disabled) redoInk.focus({ preventScroll: true });
      if (active === redoInk && redoInk.disabled && !undoInk.disabled) undoInk.focus({ preventScroll: true });
    }
    const changeInkHistory=pens.change;
    const hide = button(local(['隐藏放映墨迹', 'Hide slideshow ink']), () => {
      hideInk = !hideInk;
      updateIconButton(hide, local(hideInk ? ['恢复放映墨迹', 'Restore slideshow ink'] : ['隐藏放映墨迹', 'Hide slideshow ink']), hideInk ? 'eye-off' : 'eye');
      hide.setAttribute('aria-pressed', String(hideInk));
      if (inkCanvas) inkCanvas.layer.style.visibility = hideInk ? 'hidden' : 'visible';
    }, 'eye');
    function refreshInk() {
      inkCanvas?.cancel();
      pen.setAttribute('aria-pressed', String(pens.tool()==='pen'));
      focus.setAttribute('aria-pressed', String(pens.tool()==='focus'));
      if (inkCanvas) {
        pens.focusMarker(inkCanvas.marker);
        inkCanvas.draw(pens.page().strokes);
      }
      syncInkHistory();
    }
    pen.setAttribute('aria-pressed', 'false');
    focus.setAttribute('aria-pressed', 'false');
    hide.setAttribute('aria-pressed', 'false');
    let history = slideShowHistory();
    let parentShow: {
      pages: Fields[]; index: number; history: ReturnType<typeof slideShowHistory>;
      navigation: ReturnType<ReturnType<typeof slideShowNavigation>['save']>; remaining?: number;
    } | undefined;
    const showAudio = slideShowAudio(stage);
    const suspension = slideShowPause(stage,cueAudio,advanceClock);
    let paused = false;
    const pause = (value: boolean) => {
      paused = value;
      suspension.suspend(paused || !!blank);
    };
    let cues: (() => void)[][] = [];
    let step = 0;
    type ZoomVisit={parent:number;path:number[]};
    const visits:ZoomVisit[]=[];
    const zoomDestination=(direction:1|-1)=>{
      const visit=visits.at(-1);
      if(!visit)return;
      const index=visit.path.indexOf(current);
      if(index>=0)return visit.path[index+direction]??visit.parent;
      return undefined;
    };
    function back(): void {
      if (preparing) return;
      if (blank) { setBlank(''); return }
      if (paused) { pause(false); return }
      const key = history.last();
      if (key) {
        history.remove(key);
        if (key.startsWith('step:')) step--;
        syncForward();
      } else if (zoomDestination(-1)!==undefined || current > 0 || loop) jump(zoomDestination(-1)??(current > 0 ? current - 1 : slides.length - 1), true);
    }
    const canAdvance = () => zoomDestination(1)!==undefined || current < slides.length - 1 || loop;
    const nextSlide = () => zoomDestination(1)??(current + 1 < slides.length ? current + 1 : 0);
    function setBlank(mode: typeof blank): void {
      blank = mode;
      stage.dataset.blank = mode;
      saveFrame.disabled = !!mode;
      if (mode && inkCanvas) inkCanvas.marker.hidden = true;
      black.setAttribute('aria-pressed', String(mode === 'black'));
      white.setAttribute('aria-pressed', String(mode === 'white'));
      suspension.suspend(paused || !!blank);
    }
    function advance(): void {
      if (preparing) return;
      if (blank) { setBlank(''); return }
      if (paused) { pause(false); return }
      const reveal = cues[step];
      if (reveal) {
        history.finish(step ? 'step:' + (step - 1) : 'entry');
        history.run('step:' + step++, reveal);
      } else if (canAdvance()) jump(nextSlide());
      else if (parentShow) { switchShow(); return }
      else if (!options.rehearsal) { closeShow(); return }
      syncForward();
    }
    function syncForward(): void {
      previous.disabled = current === 0 && zoomDestination(-1)===undefined && !loop && !history.last();
      const end = !canAdvance() && step === cues.length;
      forward.disabled = end && options.rehearsal === true;
      updateIconButton(forward, end && parentShow ? local(['返回原放映','Return to show'])
        : end && !options.rehearsal ? local(['结束放映', 'End show']) : app.tr('nextPage'),
        end && !options.rehearsal ? 'square' : 'chevron-right');
    }
    function releaseCue(): void {
      cueRequest += 1;
      loopingCue = false;
      cueAudio.pause();
      cueAudio.removeAttribute('src');
      cueAudio.load();
    }
    function playCue(transition: Fields): void {
      const sound = obj(transition.sound);
      const resource = text(sound.resourceId);
      if (!resource && !sound.unavailable && transition.stopSound !== true && loopingCue) return;
      releaseCue();
      if (!resource) return;
      const index = cueRequest;
      loopingCue = sound.loop === true;
      app.act(async () => {
        try {
          const url = await tools.media(resource,showSource);
          if (cueRequest !== index || !dialog.open) return;
          cueAudio.loop = loopingCue;
          cueAudio.src = url;
          await cueAudio.play();
        } catch (error) {
          if (cueRequest === index && dialog.open) throw error;
        }
      });
    }
    const jump = (next: number, returning = false, remaining?: number) => {
      preparing?.abort();
      const pending = preparing = new AbortController();
      const index = Math.max(0, Math.min(slides.length - 1, next));
      const page = itemAt(slides, index);
      const signal = AbortSignal.any([pending.signal, showSource.signal]);
      const { promise: visible, resolve: reveal } = Promise.withResolvers<void>();
      const { surface, ready } = tools.render(base, page, showSource, showRevision,
        { signal, visible, action: act, audio: showAudio });
      advanceClock.cancel();
      stage.setAttribute('aria-busy', 'true');
      app.act(async () => {
        try {
          const [missing] = await Promise.all([ready(), waitForSlideBackgrounds(surface), waitForSlideTextPaint(surface)]);
          if (missing) surface.dataset.unavailableAssets = String(missing);
          if (signal.aborted || !dialog.open) return;
          preparing = undefined;
          stage.removeAttribute('aria-busy');
          enter(index, page, surface, pending, returning, remaining);
          reveal();
        } catch (error) {
          if (signal.aborted) return;
          pending.abort();
          preparing = undefined;
          stage.removeAttribute('aria-busy');
          throw error;
        }
      });
      function act(action: Fields, node: HTMLElement, hover: boolean) {
        if (blank) return;
        if (hover) {
          if (hoveredShape === node) return;
          hoveredShape = node;
        }
        playActionSound(action);
        if (action.kind === 'slide') {
          if (isList(action.zoomSlideIds)) {
            // Honor the active custom show's membership and hidden slides.
            const path=action.zoomSlideIds.map(id=>slides.findIndex(item=>item.id===id))
              .filter(index=>index>=0&&index!==current);
            if(path.length) {
              if(action.returnToParent===true && visits.length<64)visits.push({parent:current,path});
              jump(itemAt(path, 0));
            }
          } else {
            const destination = slides.findIndex(item => item.partPath === action.target);
            if (destination >= 0 && destination !== current) jump(destination);
          }
        } else if (action.kind === 'relative') {
          if (action.jump === 'endShow') { closeShow(); return }
          const destination = action.jump === 'nextSlide' ? current + 1 : action.jump === 'previousSlide' ? current - 1
            : action.jump === 'firstSlide' ? 0 : slides.length - 1;
          if (destination >= 0 && destination < slides.length && destination !== current) jump(destination);
        }
      }
    };
    // Mount the next frame only after its own pictures have decoded. Until then
    // the old page, counter, media and animation history still agree.
    function enter(index: number, page: Fields, surface: HTMLElement, pending: AbortController,
      returning: boolean, remaining?: number) {
      const focusInSlide = viewport.contains(viewport.ownerDocument.activeElement);
      while(visits.length&&!itemAt(visits, visits.length-1).path.includes(index))visits.pop();
      navigation.changed(presentedSurface ? current : undefined,index);
      paused = false;
      suspension.reset();
      advanceClock.cancel();
      cancelTransition?.();
      if (presentedSurface) history.leave(current, presentedSurface);
      showAudio.jump(index);
      slidePlayback?.abort();
      slidePlayback = pending;
      recordRehearsed();
      const source = presentedSurface ? slides[current] : undefined;
      current = index;
      rehearsalSlide = text(page.id);
      rehearsalEntered = performance.now();
      const { width, height } = slideDimensions(base, page);
      stage.style.setProperty('--office-show-ratio', String(width / height));
      const previousSurface = presentedSurface;
      presentedSurface = surface;
      viewport.replaceChildren(surface);
      const recording = obj(page.showRecording);
      if (useTimings && settings.showNarration === true && !recording.ambiguous && !options.recording && !reducedMotion) {
        const points = recording.points;
        if (laserTrace(points)) playSlideLaserRecording(surface, points, width, height, text(settings.laserColor), slidePlayback.signal);
      }
      stage.dataset.slideId = text(page.id);
      slideInkEvents?.abort();
      slideInkEvents = new AbortController();
      const id = text(page.id);
      inkCanvas = mountSlideInk(surface, { width, height }, slideInkEvents.signal, {
        tool: () => blank ? undefined : pens.tool(),
        brush:pens.brush, commit:pens.add, moveFocus:pens.moveFocus,
        erase:event=>{ if (inkCanvas) pens.erase(inkCanvas.layer,event) },
      });
      pens.focusMarker(inkCanvas.marker);
      inkCanvas.draw(pens.page(id).strokes);
      inkCanvas.layer.style.visibility = hideInk ? 'hidden' : 'visible';
      syncInkHistory();
      syncPresenter();
      currentLabel.textContent = `${current + 1} / ${slides.length}`;
      hiddenLabel.hidden = page.hidden !== true;
      pagePicker.value = String(current);
      const saved = returning ? history.get(current) : undefined;
      step = 0;
      cues = [];
      const events = new Map<string, (() => void)[]>();
      const animations = settings.showAnimation === false ? [] : list(page.animations);
      // Still index media on return visits even when animations are disabled.
      const shapes = new Map<string, HTMLElement>();
      if (animations.length || saved?.media.size) {
        for (const shape of surface.querySelectorAll<HTMLElement>('[data-presentation-shape]')) {
          const key = shape.dataset.presentationShape;
          if (key !== undefined) shapes.set(key, shape);
        }
      }
      let bookmarkShapes: Map<string, Fields> | undefined;
      const initialEffects = new Set<HTMLElement>();
      const shapeCues = new Map<HTMLElement, Array<() => void>>();
      const shapeTiming = new Map<HTMLElement, { start: number; end: number }>();
      const playback = slidePlayback.signal;
      const immediate: (() => void)[] = [];
      let group = immediate;
      let previousStart = 0;
      let previousEnd = 0;
      for (const effect of animations) {
        const key = text(effect.targetShapeId);
        const node = shapes.get(key);
        if (!node || (!supportedSlideEffect(effect) && effect.timingOnly !== true)) continue;
        const trigger = effect.trigger === 'shapeClick' ? shapes.get(text(effect.triggerShapeId)) : undefined;
        if (effect.trigger === 'shapeClick' && !trigger) continue;
        const bookmark = effect.trigger === 'mediaBookmark' ? slideAnimationMediaBookmark(effect,
          bookmarkShapes ??= new Map(slideTargets(list(page.elements)).map(({ shape }) => [text(shape.id), shape]))) : undefined;
        const frame = bookmark && shapes.get(text(bookmark.shape.id))?.querySelector<HTMLElement>(':scope > .office-slide-media-frame');
        if (effect.trigger === 'mediaBookmark' && (!bookmark || !frame || frame.dataset.slideMediaStatus)) continue;
        const { targets, byParagraph, interval } = slideAnimationTargets(node, effect,playback);
        if (!targets.length) continue;
        if (effect.presetClass === 'entr' || effect.presetClass === 'exit') {
          for (const target of targets) {
            if (!initialEffects.has(target) && effect.presetClass === 'entr') target.style.opacity = '0';
            initialEffects.add(target);
          }
        }
        const authoredDelay = Math.max(0, number(effect.delayMs));
        const duration = slideEffectDuration(effect);
        const play = (target: HTMLElement, delay: number) => {
          if (playback.aborted) return;
          history.track(playSlideEffect(target, surface, effect, delay, reducedMotion));
        };
        if (bookmark && frame) {
          const key = 'bookmark:' + events.size;
          const actions = targets.map((target, index) => () => play(target, authoredDelay + (index ? index * (byParagraph ? duration : interval) : 0)));
          events.set(key, actions);
          frame.addEventListener(slideMediaReady, event => {
            if (!('detail' in event) || !isObject(event.detail)) return;
            const { media, signal } = event.detail;
            if (!(media instanceof HTMLMediaElement) || !(signal instanceof AbortSignal)) return;
            const trim = obj(bookmark.shape.mediaTrim);
            observeSlideMediaBookmark(media, bookmark.timeMs, AbortSignal.any([signal, playback]), () => {
              history.run(key, actions);
            }, { startMs: number(trim.startMs), endMs: number(trim.endMs) });
          }, { signal: playback });
          continue;
        }
        if (trigger) {
          const effects = shapeCues.get(trigger) ?? [];
          const last = shapeTiming.get(trigger) ?? { start: 0, end: 0 };
          const offset = pptxCueStart(effect.sequenceTrigger,last);
          const start = offset + authoredDelay;
          if (!Number.isFinite(start)) continue;
          targets.forEach((target, index) => effects.push(() => play(target, start + (index ? index * (byParagraph ? duration : interval) : 0))));
          shapeTiming.set(trigger, { start, end: start + duration * (byParagraph ? targets.length : 1) + interval*(targets.length-1) });
          shapeCues.set(trigger, effects);
          continue;
        }
        if (effect.trigger === 'onClick' || effect.trigger === 'clickEffect') {
          group = [];
          cues.push(group);
          previousStart = 0;
          previousEnd = 0;
        }
        const delay = authoredDelay + pptxCueStart(effect.trigger,{ start:previousStart, end:previousEnd });
        if (!Number.isFinite(delay)) continue;
        previousStart = delay;
        previousEnd = delay + duration * (byParagraph ? targets.length : 1) + interval*(targets.length-1);
        if (byParagraph && (effect.trigger === 'onClick' || effect.trigger === 'clickEffect') && targets.length) {
          group.push(() => play(itemAt(targets, 0), delay));
          for (const paragraph of targets.slice(1)) {
            group = [() => play(paragraph, authoredDelay)];
            cues.push(group);
          }
          previousStart = authoredDelay;
          previousEnd = authoredDelay + duration;
        } else targets.forEach((target, index) => group.push(() => play(target, delay + (index ? index * (byParagraph ? duration : interval) : 0))));
      }
      for (const [trigger, effects] of shapeCues) {
        trigger.classList.add('office-slide-link');
        trigger.tabIndex = 0;
        trigger.setAttribute('role', 'button');
        trigger.setAttribute('aria-label', trigger.getAttribute('aria-label') || trigger.textContent?.trim()
          || local(['触发对象动画', 'Trigger object animation']));
        const key = 'shape:' + trigger.dataset.presentationShape;
        events.set(key, effects);
        const activate = (event: Event) => {
          if (blank || playback.aborted) return;
          event.preventDefault();
          event.stopImmediatePropagation();
          history.run(key, effects);
          syncForward();
        };
        trigger.addEventListener('click', activate, { capture: true });
        trigger.addEventListener('keydown', event => { if (event.key === 'Enter' || event.key === ' ') activate(event) }, { capture: true });
      }
      events.set('entry', immediate);
      if (saved) {
        for (const { key, elapsed } of saved.steps) {
          const actions = key.startsWith('step:') ? cues[step++] : events.get(key);
          if (actions) history.run(key, actions, elapsed);
        }
        for (const [id, position] of saved.media) {
          shapes.get(id)?.querySelector('.office-slide-media-frame')?.dispatchEvent(
            new CustomEvent(resumeSlideMedia, { detail: position }));
        }
      } else history.run('entry', immediate);
      syncForward();
      const transition = obj(page.transition);
      cancelTransition = playSlideTransition(surface, transition, obj(page.transitionFallback), { ...optionalField('surface', previousSurface),
        source: list(source?.elements), destination: list(page.elements) });
      playCue(transition);
      advanceClock.enter(remaining===undefined?transition:{...transition,advanceAfterMs:Math.ceil(remaining)},
        useTimings && canAdvance(),()=>jump(nextSlide()),!!blank);
      if (blank) suspension.suspend(true);
      if (focusInSlide) stage.focus({ preventScroll: true });
    }
    function switchShow(route?: Fields[]) {
      // Index zero in a custom route can be a repeated page from the parent.
      // Each route therefore needs its own occurrence history and media clocks.
      if (route?.length && !parentShow) {
        if (presentedSurface) history.leave(current,presentedSurface);
        parentShow={ pages:[...slides],index:current,history,navigation:navigation.save(),...optionalField('remaining', advanceClock.remaining()) };
        history=slideShowHistory();
        navigation.restore();
        loop=false;
        slides.splice(0,slides.length,...route);
        presentedSurface=undefined;
        showAudio.jump(-1);
        fillPicker();
        jump(0);
      } else if (!route && parentShow) {
        const previous=parentShow;
        parentShow=undefined;
        history.dispose();
        history=previous.history;
        navigation.restore(previous.navigation);
        loop=settings.loop===true;
        slides.splice(0,slides.length,...previous.pages);
        presentedSurface=undefined;
        showAudio.jump(-1);
        fillPicker();
        jump(previous.index,true,previous.remaining);
      }
      stage.focus({preventScroll:true});
    }
    const timer = showTimer(app,lifetime,dialog);
    const navigation = slideShowNavigation({
      timer:timer.entries,focusTarget,
      viewTools:()=>[
        {label:local(['演讲备注','Speaker notes']),split:true,disabled:!allowsPresenter,run:()=>switchPresenter(true),
          selected:!!presenter&&!presenter.root.querySelector<HTMLElement>('.office-presenter-notes')?.hidden},
        {label:presenter?local(['使用幻灯片放映','Use slide show']):local(['使用演讲者视图','Use presenter view']),
          disabled:!allowsPresenter||!!audience,run:()=>switchPresenter(false)},
      ],
      dialog, stage, viewport, slides, all, local, position:()=>current, jump, forward, previous, hideInk:hide, pens:pens.menu, focus:pens.focusMenu, black, white,
      canPause:()=>!blank && (suspension.active() || useTimings && canAdvance()
        && typeof obj(slides[current]?.transition).advanceAfterMs==='number'),
      paused:()=>paused, pause, end:closeShow, thumbnail,
      nested:()=>!!parentShow, route:switchShow,
      routes:options.rehearsal||options.recording ? [] : list(base.customShows).map(route=>({
        name:text(route.name),pages:strings(route.slideIds) ? slideShowPages(base, route.slideIds, cursor.slide) : [],
      })),
    });
    const saveFrame = button(local(['导出放映帧', 'Export slideshow frame']), () => app.act(async () => {
      const surface = presentedSurface;
      if (blank || !surface?.isConnected || preparing || !viewport.contains(surface)) return;
      const name = 'slide-' + (current + 1) + '-frame.png';
      const captured = await exportOfficeObjectImage(surface, surface, 1, true);
      tools.download(captured, name);
    }), 'image-down');
    controls.append(previous, currentLabel, hiddenLabel, forward, pagePicker, black, white, pen, focus, hide, undoInk, redoInk, saveFrame,
      button(app.tr('close'), closeShow, 'x'));
    const disposeChrome = mountSlideshowChrome(dialog,controls);
    let rehearsalClock: number | undefined;
    if (saveRehearsal) {
      const elapsed = element('output','office-slide-rehearsal-time');
      const refresh = () => {
        const ms = Math.max(0,performance.now()-rehearsalEntered);
        let total = ms;
        for (const [id,duration] of rehearsed) if (id!==rehearsalSlide) total += duration;
        const duration = (n:number)=>(n/1000).toFixed(1)+'s';
        elapsed.textContent = local(['当前页','Current'])+' '+duration(ms)+' · '+local(['总计','Total'])+' '+duration(total);
      };
      const retry = button(local(['重新排练此页','Retry slide']),()=>{
        jump(current);
        if (rehearsalSlide) rehearsed.delete(rehearsalSlide);
        refresh();
        stage.focus();
      },'rotate-ccw');
      controls.insertBefore(elapsed,controls.lastChild);
      controls.insertBefore(retry,controls.lastChild);
      controls.insertBefore(saveRehearsal, controls.lastChild);
      rehearsalClock=window.setInterval(refresh,100);
    }
    stage.addEventListener('click', event => {
      if (blank) { setBlank(''); return }
      if (event.target instanceof Element && event.target.closest('a, button, audio, video')) return;
      if (!kiosk && (step < cues.length || obj(slides[current]?.transition).advanceOnClick !== false)) advance();
    });
    let finished = false;
    function finishShow(): void {
      if (finished) return;
      finished = true;
      preparing?.abort();
      showSource.close();
      advanceClock.cancel();
      cancelTransition?.();
      history.dispose();
      parentShow?.history.dispose();
      navigation.dispose();
      disposeChrome();
      window.clearInterval(rehearsalClock);
      timer.dispose();
      suspension.reset();
      showAudio.jump(-1);
      slidePlayback?.abort();
      releaseCue();
      slideInkEvents?.abort();
      pens.dispose();
      presenter?.dispose();
      if (keepInk && pens.hasMarks() && !lifetime.aborted) {
        const commands = all.flatMap(page => pens.page(text(page.id)).strokes
          .map(stroke => slideInkCommand(text(page.id), slideDimensions(base, page), stroke)));
        if (commands.length) app.act(() => tools.commit(commands));
      }
      if (audience && !audience.window.closed) audience.window.close();
      if (!lifetime.aborted && !options.rehearsal && !options.recording && navigation.selected() !== undefined) {
        const visible = slides[current];
        const page = visible ? all.indexOf(visible) : -1;
        if (page !== -1 && page !== cursor.slide) cursor.openPage(page+1);
      }
      dialog.remove();
      if (slideshow?.dialog === dialog) {
        slideshow = undefined;
        if (options.restoreFocus) options.restoreFocus();
        else if (!lifetime.aborted && deck.document?.id === sourceId && host.isConnected && !host.closest('[hidden]')) {
          const target = trigger ? tools.focusTarget(trigger, triggerId) : returnFocus;
          if (target instanceof HTMLElement && target.isConnected) target.focus({ preventScroll: true });
        }
      }
    }
    function closeShow(): void {
      if (canKeepInk && !keepInk && pens.hasMarks() && !lifetime.aborted && dialog.open) {
        navigation.confirmInk(value=>{keepInk=value;exitShow()});
      } else exitShow();
    }
    function exitShow(): void {
      dialog.close();
      // A fullscreen audience can hide the presenter and delay its dialog close event.
      finishShow();
    }
    dialog.addEventListener('close', finishShow, { once: true });
    dialog.addEventListener('cancel', event => { event.preventDefault(); closeShow() });
    const showKey = (event: KeyboardEvent) => {
      if (kiosk && event.key !== 'Escape') { event.preventDefault(); return }
      if (event.defaultPrevented || event.isComposing || navigation.onKey(event)) return;
      if (event.key === 'Escape') { event.preventDefault(); if (pens.escape()) return; if (parentShow) switchShow(); else closeShow(); return }
      const target = event.target instanceof Element ? event.target : null;
      if (target?.closest?.('select, input, textarea, [contenteditable=true]') || event.altKey) return;
      const key = event.key.toLowerCase();
      if (event.ctrlKey || event.metaKey) {
        if (key === 'z' || key === 'y') {
          event.preventDefault();
          if (!event.repeat) changeInkHistory(key === 'y' || event.shiftKey);
        }
        return;
      }
      if (key === 'b' || key === '.') { event.preventDefault(); if (!event.repeat) setBlank(blank === 'black' ? '' : 'black'); return }
      if (key === 'w' || key === ',') { event.preventDefault(); if (!event.repeat) setBlank(blank === 'white' ? '' : 'white'); return }
      if (target?.closest?.('audio, video') && (key.startsWith('arrow') || key === ' ')) return;
      if (key === 'arrowleft' || key === 'arrowup' || key === 'pageup' || key === 'backspace' || key === 'p') {
        event.preventDefault();
        if (event.repeat) return;
        back();
      }
      if (key === 'arrowright' || key === 'arrowdown' || key === 'pagedown' || key === 'n'
        || (key === ' ' || key === 'enter') && !target?.closest?.('a, button, [role="button"], [role="link"], video, audio')) {
        event.preventDefault();
        if (!event.repeat) advance();
      }
    };
    dialog.addEventListener('keydown', showKey);
    if (audience && presenter) {
      audience.root.append(stage);
      audience.window.addEventListener('keydown', showKey);
      audience.window.addEventListener('pagehide', () => { if (dialog.open) closeShow() }, { once: true });
      dialog.append(presenter.root);
    } else dialog.append(stage);
    dialog.append(controls, cueAudio, actionAudio);
    dialog.addEventListener('close',stopActionSound,{once:true});
    const restart = button(local(['从最新版本重新放映', 'Restart with latest revision']), () => {
      if (lifetime.aborted || deck.document?.id !== sourceId || pens.hasMarks() || !dialog.open) return;
      exitShow();
      present(show, options);
    }, 'refresh-cw');
    const syncSource = () => {
      restart.hidden = !allowsPresenter || !!audience || text(deck.snapshot.snapshot) === version;
      restart.disabled = restart.hidden || pens.hasMarks();
    };
    syncSource();
    controls.insertBefore(restart, controls.lastChild);
    slideshow = { dialog, close: exitShow, syncSource };
    window.document.body.append(dialog);
    dialog.showModal();
    setBlank('');
    app.act(async () => {
      try { await showSource.ready }
      catch (error) {
        if (showSource.signal.aborted) return;
        exitShow();
        throw error;
      }
      if (dialog.open && !showSource.signal.aborted) jump(current);
    });
    if (!audience) stage.focus({ preventScroll: true });
  }

  const player = { present, keepInk: false, get active() { return slideshow } };
  return player;
}

const laserTrace = arrayOf(shape({ last: flag, timeMs: optional(finite), x: optional(finite), y: optional(finite) }));
