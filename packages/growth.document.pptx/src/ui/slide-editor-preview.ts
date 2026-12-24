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
import type { SlidePatch } from './slide-command.js';
import { optionalField, numeric as number, object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { element } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { previewSlideAnimations } from './slide-animation-playback.js';
import { slidePaintCss } from './slide-background.js';
import { slideTargets } from './slide-canvas-controls.js';
import { slidePaletteCss, type SlideColor } from './slide-color-picker.js';
import type { SlideEditorCursor, SlidePanelState } from './slide-editor-host.js';
import type { createPresentationMedia } from './slide-media-frame.js';
import { slideDimensions } from './slide-player.js';
import type { SlideAssetScope } from './slide-resources.js';
import { slideBackgroundPattern } from './slide-shape-geometry.js';
import { openSlideShapeMerge, type SlideMergeOperation, readSlideMergePreview } from './slide-shape-merge.js';
import { playSlideTransition, previewUsesPreviousSlide } from './slide-transition-player.js';

type SlidePreviewHost = {
  panes: SlidePanelState;
  inspector: HTMLElement;
  media: ReturnType<typeof createPresentationMedia>;
  readonly animation: string | undefined;
  selectAnimation(id: string, target: string, control: string): void;
  prepare(surface: HTMLElement): void;
  renderPrevious(base: Fields, previous: Fields): HTMLElement;
  renderSample(base: Fields, item: Fields, work: SlideAssetScope): HTMLElement;
};

export function createSlideEditorPreview(context: SlideEditorCursor, host: SlidePreviewHost) {
  const { app, ribbon, documentRoot, currentSlide, currentSlideSurface, read } = context;
  const { inspector, media, panes } = host;
  const local = (caption: Caption) => officeLabel(app, caption);
  let editorSlidePreview: {
    kind: 'animation' | 'transition' | 'background' | 'merge'; surface: HTMLElement; controller: AbortController; animationId?: string;
  } | undefined;

  function syncSlidePreviewControls(): void {
    for (const area of [ribbon, inspector]) {
      for (const node of area.querySelectorAll<HTMLButtonElement>('button[data-slide-preview-stop]')) {
        node.disabled = node.dataset.slidePreviewStop !== editorSlidePreview?.kind;
      }
      for (const node of area.querySelectorAll<HTMLButtonElement>('button[data-slide-animation-preview]')) {
        node.setAttribute('aria-pressed', String(editorSlidePreview?.kind === 'animation'
          && node.dataset.slideAnimationPreview === (editorSlidePreview.animationId ?? '')));
      }
      area.querySelector<HTMLButtonElement>('button[data-slide-transition-preview]')
        ?.setAttribute('aria-pressed', String(editorSlidePreview?.kind === 'transition'));
    }
  }

  function stopSlidePreview(kind?: NonNullable<typeof editorSlidePreview>['kind']): void {
    if (!editorSlidePreview || kind && editorSlidePreview.kind !== kind) return;
    const { controller, surface } = editorSlidePreview;
    editorSlidePreview = undefined;
    controller.abort();
    delete surface.dataset.slideEditorPreview;
    syncSlidePreviewControls();
  }

  function beginSlidePreview(kind: NonNullable<typeof editorSlidePreview>['kind'], surface: HTMLElement, animationId?: string): AbortSignal {
    stopSlidePreview();
    host.prepare(surface);
    const controller = new AbortController();
    editorSlidePreview = { kind, surface, controller, ...optionalField('animationId', animationId) };
    surface.dataset.slideEditorPreview = kind;
    syncSlidePreviewControls();
    const { signal } = controller;
    const finish = () => { if (editorSlidePreview?.controller === controller) stopSlidePreview() };
    context.lifetime.addEventListener('abort', finish, { once: true, signal });
    context.signal?.addEventListener('abort', finish, { once: true, signal });
    window.addEventListener('keydown', event => {
      if (event.key !== 'Escape' || window.document.querySelector('.overlay-layer :is(.form-popover, .menu)')) return;
      event.preventDefault();
      event.stopImmediatePropagation();
      finish();
    }, { capture: true, signal });
    return signal;
  }

  function previewSlideAnimation(effect?: Fields): void {
    const surface = currentSlideSurface();
    if (!surface) return;
    const animationId = effect ? text(effect.id) : undefined;
    if (effect && animationId && animationId !== host.animation) host.selectAnimation(animationId, text(effect.targetShapeId), 'preview');
    const signal = beginSlidePreview('animation', surface, animationId);
    const page = currentSlide();
    const effects = effect ? [effect] : list(page.animations);
    const shapes = new Map(slideTargets(list(page.elements)).map(({ shape }) => [text(shape.id), shape]));
    const playback = previewSlideAnimations(surface, effects, shapes, signal, !effect, media.preview);
    app.act(async () => {
      try { await playback }
      catch (error) { if (!signal.aborted) throw error }
      finally { if (!signal.aborted) stopSlidePreview('animation') }
    });
  }

  function previewSlideBackground(fill: string | Fields): (() => void) | undefined {
    const surface = currentSlideSurface();
    if (!surface) return;
    const { width, height } = slideDimensions(context.presentation, currentSlide());
    const background = typeof fill === 'string' ? fill : fill.kind === 'pattern'
      ? slideBackgroundPattern(fill, width, height) : slidePaintCss(fill);
    if (!background) return;
    const signal = beginSlidePreview('background', surface);
    const color = surface.style.background;
    surface.style.background = background;
    signal.addEventListener('abort', () => { surface.style.background = color }, { once: true });
    return () => { if (!signal.aborted) stopSlidePreview('background') };
  }
  function previewSlideObjectColor(kind: 'fill' | 'line', paint: SlideColor): (() => void) | undefined {
    const surface = currentSlideSurface();
    if (!surface) return;
    const paintColor = slidePaletteCss(paint);
    const undo: (() => void)[] = [];
    const set = (node: HTMLElement | SVGElement, property: 'fill' | 'stroke' | 'background-color' | 'border-color') => {
      const original = node.style.getPropertyValue(property);
      node.style.setProperty(property, paintColor);
      undo.push(() => {
        if (original) node.style.setProperty(property, original);
        else node.style.removeProperty(property);
      });
    };
    for (const id of context.shapes) {
      const node = surface.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(id) + '"]');
      if (!node) continue;
      const paths = [...node.querySelectorAll<SVGPathElement>(':scope > .office-slide-geometry > path')];
      if (!paths.length) { set(node, kind === 'fill' ? 'background-color' : 'border-color'); continue }
      const visible = paths.filter(path => path.style[kind === 'fill' ? 'fill' : 'stroke'] !== 'none');
      for (const path of visible.length ? visible : paths.slice(0, 1)) set(path, kind === 'fill' ? 'fill' : 'stroke');
    }
    return () => { undo.forEach(restore => restore()) };
  }

  function previewSlideShapeMerge(anchor: HTMLElement, label: Caption, operation: SlideMergeOperation, ids: string[]): void {
    const surface = currentSlideSurface(), item = currentSlide();
    const first = ids[0];
    if (!surface || !first || typeof item.id !== 'string') return;
    const parent = slideTargets(list(item.elements)).find(({ shape }) => shape.id === first)?.parent;
    const node = surface.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(first) + '"]');
    if (!node?.parentElement) return;
    const size = obj(context.presentation.slideSize), children = obj(parent?.childBounds), rect = obj(parent?.bounds);
    const frame = { x: number(children.x), y: number(children.y),
      width: number(children.width) || number(rect.width) || number(size.width),
      height: number(children.height) || number(rect.height) || number(size.height) };
    if (!(frame.width > 0 && frame.height > 0)) return;
    const pageChoice = context.pageChoice, selectionChoice = context.selectionChoice;
    const signal = beginSlidePreview('merge', surface);
    const spec = { slideId: item.id, shapeIds: ids, operation };
    openSlideShapeMerge(app, anchor, label, node.parentElement, frame, signal, async () => {
      await context.pendingMutation;
      signal.throwIfAborted();
      const { content } = await read({ view: 'presentation-shape-merge', ...spec }, signal);
      return readSlideMergePreview(content);
    }, async revision => {
      await context.pendingMutation;
      if (!context.editable || pageChoice !== context.pageChoice || selectionChoice !== context.selectionChoice
        || currentSlide().id !== spec.slideId) return;
      const { content } = await read({ view: 'presentation-revision' });
      if (!context.editable || currentSlide().id !== spec.slideId || content.revision !== revision || pageChoice !== context.pageChoice || selectionChoice !== context.selectionChoice) {
        throw new Error(local(['所选形状已更新。请重新预览合并。', 'The selected shapes changed. Preview the merge again.']));
      }
      await context.edit({ kind: 'presentation.mergeShapes', ...spec });
    }, () => { if (!signal.aborted) stopSlidePreview('merge') });
  }

  function previewSlideTransition(): void {
    const base = context.presentation;
    const pages = list(base.slides);
    const current = pages[context.slide];
    const surface = currentSlideSurface();
    if (!current || !surface) return;
    const transition = obj(current.transition);
    const fallback = obj(current.transitionFallback);
    const previous = pages[context.slide - 1];
    const signal = beginSlidePreview('transition', surface);
    const cancel = playSlideTransition(surface, transition, fallback, {
      preview: true, source: list(previous?.elements), destination: list(current.elements),
      ...optionalField('surface', previous && previewUsesPreviousSlide(transition, fallback)
        ? host.renderPrevious(base, previous) : undefined),
      finished: () => { if (!signal.aborted) stopSlidePreview('transition') },
    });
    if (cancel) signal.addEventListener('abort', cancel, { once: true });
    const sound = text(obj(transition.sound).resourceId);
    if (sound) {
      const audio = element('audio', 'office-slide-transition-preview-audio');
      audio.hidden = true;
      surface.append(audio);
      signal.addEventListener('abort', () => {
        audio.pause();
        audio.removeAttribute('src');
        audio.load();
        audio.remove();
      }, { once: true });
      if (!cancel) audio.addEventListener('ended', () => stopSlidePreview('transition'), { once: true, signal });
      app.act(async () => {
        try {
          const url = await media.resources.media(sound);
          if (signal.aborted) return;
          audio.src = url;
          await audio.play();
        } catch (error) {
          if (signal.aborted) return;
          stopSlidePreview('transition');
          throw error;
        }
      });
    }
    if (!cancel && !sound) stopSlidePreview('transition');
  }

  let themePreview: AbortController | undefined;
  function previewSlideTheme(command?: SlidePatch): void {
    themePreview?.abort();
    themePreview = undefined;
    const version = context.document?.revision;
    if (!command || !context.editable || version === undefined) return;
    const selection = panes.master;
    const surface = selection ? documentRoot.querySelector<HTMLElement>('.office-master-paper') : currentSlideSurface();
    if (!surface) return;
    const pageId = currentSlide().id;
    const base = context.presentation;
    const controller = themePreview = new AbortController();
    const signal = AbortSignal.any([controller.signal, context.lifetime, ...(context.signal ? [context.signal] : [])]);
    const close = () => controller.abort();
    const timer = window.setTimeout(() => {
      void (async () => {
        const { content } = await read({ view: 'presentation-theme-preview', ...command, pageId, designPartPath: selection?.partPath }, signal);
        if (signal.aborted || version !== context.document?.revision || !surface.isConnected || panes.master !== selection) return;
        const page = obj(content.page);
        const parent = obj(content.master);
        const auxiliary = surface.dataset.masterCanvas && surface.dataset.masterCanvas !== 'slide';
        const size = obj(auxiliary ? base.notesSize : base.slideSize);
        const item = selection ? {
          ...page, ...size, background: page.background ?? parent.background,
          elements: list(page.effectiveElements ?? page.elements).filter(e =>
            !e.hidden && obj(page.headerFooter)[text(obj(e.placeholder).type)] !== false),
          inheritedElements: page.showMasterShapes !== false ? list(parent.elements).filter(e => !e.placeholder) : [],
        } : page;
        if (!page.partPath) return;
        const work = media.resources.assets(signal, version);
        const rendered = host.renderSample(base, item, work);
        const thumbnails = surface.querySelector(':scope > .office-handout-master-layout');
        if (thumbnails) rendered.append(thumbnails.cloneNode(true));
        rendered.classList.add('office-slide-theme-preview');
        rendered.dataset.themeSample = text(command.themePartPath);
        rendered.inert = true;
        await work.ready();
        if (signal.aborted || !surface.isConnected || context.document?.revision !== version || panes.master !== selection || currentSlide().id !== pageId) return;
        surface.append(rendered);
        signal.addEventListener('abort', () => rendered.remove(), { once: true });
      })().catch(() => close());
    }, 100);
    signal.addEventListener('abort', () => window.clearTimeout(timer), { once: true });
    window.addEventListener('keydown', event => { if (event.key === 'Escape') close() }, { signal, capture: true });
    window.addEventListener('pointerdown', close, { signal, capture: true, once: true });
    window.addEventListener('blur', close, { signal, once: true });
  }

  return {
    syncControls: syncSlidePreviewControls, stop: stopSlidePreview, animation: previewSlideAnimation,
    transition: previewSlideTransition, theme: previewSlideTheme, objectColor: previewSlideObjectColor,
    background: previewSlideBackground, merge: previewSlideShapeMerge,
  };
}
