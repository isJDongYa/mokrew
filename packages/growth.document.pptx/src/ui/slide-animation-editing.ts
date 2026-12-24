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
import { motionSettings } from './slide-motion-coordinates.js';
import type { SlideCommand } from './slide-command.js';
import { records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { drawSlideMotion, mountSlideMotionPath, type MotionDrawing } from './slide-motion-path.js';
import type { createSlideEditorPreview } from './slide-editor-preview.js';
import type { SlideEditorCursor } from './slide-editor-host.js';

type AnimationHost = {
  inspector: HTMLElement;
  propertiesTitle: HTMLElement;
  preview: ReturnType<typeof createSlideEditorPreview>;
  readonly open: boolean;
  reveal(): void;
  selectShape(targetId: string): void;
  syncRibbon(): void;
};

export function createSlideAnimationEditing(context: SlideEditorCursor, host: AnimationHost) {
  const { app, documentRoot, currentSlide, currentSlideSurface } = context;
  const { inspector, propertiesTitle, preview } = host;
  let activeSlideAnimation: string | undefined;
  let slideMotionPath: { surface: HTMLElement; target: HTMLElement; animationId: string; source: string;
    overlay: HTMLElement; controller: AbortController } | undefined;

  function selectSlideAnimation(animationId: string, targetId: string, control = 'select'): void {
    activeSlideAnimation = animationId;
    if (!host.open) host.reveal();
    host.selectShape(targetId);
    const row = inspector.querySelector<HTMLElement>('[data-slide-animation="' + CSS.escape(animationId) + '"]');
    row?.scrollIntoView({ block: 'nearest' });
    const target = row?.querySelector<HTMLButtonElement>('button[data-animation-control="' + CSS.escape(control) + '"]:not(:disabled)')
      ?? row?.querySelector<HTMLButtonElement>('.office-slide-animation-name');
    target?.focus({ preventScroll: true });
  }

  async function editSlideAnimation(mutation: SlideCommand): Promise<void> {
    const active = window.document.activeElement;
    const control = active instanceof HTMLElement && inspector.contains(active) ? active.dataset.animationControl : undefined;
    const before = list(currentSlide().animations);
    const index = before.findIndex(effect => effect.id === mutation.animationId);
    await context.edit(mutation);
    if (!context.editable || currentSlide().id !== mutation.slideId || !host.open) return;
    const after = list(currentSlide().animations);
    const removed = mutation.kind === 'presentation.removeAnimation';
    const next = removed ? after[Math.min(index, after.length - 1)] : after.find(effect => effect.id === mutation.animationId);
    if (next) selectSlideAnimation(text(next.id), text(next.targetShapeId), removed ? 'select' : control);
    else if (removed) {
      activeSlideAnimation = undefined;
      propertiesTitle.querySelector<HTMLButtonElement>('button:not([hidden]):not(:disabled)')?.focus({ preventScroll: true });
    }
  }

  function syncSlideMotionPath(): void {
    const effect = documentRoot.hasAttribute('data-slide-animation-open') && activeSlideAnimation
      ? list(currentSlide().animations).find(effect => effect.id === activeSlideAnimation && effect.presetClass === 'path')
      : undefined;
    const surface = effect ? currentSlideSurface() : null;
    const target = surface?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(text(effect?.targetShapeId)) + '"]');
    const source = text(effect?.motionPath);
    const animationId = text(effect?.id);
    if (slideMotionPath && slideMotionPath.surface === surface && slideMotionPath.target === target
        && slideMotionPath.animationId === animationId && slideMotionPath.source === source && slideMotionPath.overlay.isConnected) return;
    slideMotionPath?.controller.abort();
    slideMotionPath = undefined;
    if (!surface || !target || !source || !context.signal || context.signal.aborted) return;
    const slideId = text(currentSlide().id);
    const controller = new AbortController();
    const signal = AbortSignal.any([context.lifetime, context.signal, controller.signal]);
    const overlay = mountSlideMotionPath(app, surface, target, source, motionSettings(effect?.motionOrigin, effect?.motionAngle), signal, (motionPath, handle) => app.act(async () => {
      await editSlideAnimation({ kind: 'presentation.updateAnimation', slideId, animationId, motionPath });
      const updated = slideMotionPath;
      if (updated?.animationId === animationId) {
        updated.overlay.querySelector<HTMLElement>('[data-slide-motion-point="' + CSS.escape(handle) + '"]')?.focus({ preventScroll: true });
      }
    }));
    if (overlay) slideMotionPath = { surface, target, animationId, source, overlay, controller };
  }

  function drawMotion(type: MotionDrawing, shapeId: string) {
    const surface = currentSlideSurface();
    const node = surface?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(shapeId) + '"]');
    const slideId = text(currentSlide().id);
    if (!node || !surface || !slideId || !context.editable) return;
    const known = new Set(list(currentSlide().animations).map(effect => effect.id));
    preview.stop('animation');
    drawSlideMotion(app, surface, node, type, context.signal ?? context.lifetime, motionPath => app.act(async () => {
      if (!context.editable || !surface.isConnected || currentSlide().id !== slideId) return;
      await context.edit({ kind: 'presentation.addAnimation', slideId, shapeId, motionPath,
        preset: 'motion-path', durationMs: 2000, trigger: 'onClick' });
      if (currentSlide().id !== slideId) return;
      const effect = list(currentSlide().animations).find(item => !known.has(item.id) && item.targetShapeId === shapeId);
      if (effect) selectSlideAnimation(text(effect.id), shapeId);
    }));
  }

  function selectionChanged(ids: readonly string[]) {
    if (!host.open) return;
    const effects = list(currentSlide().animations).filter(effect => ids.includes(text(effect.targetShapeId)));
    if (!effects.some(effect => effect.id === activeSlideAnimation)) {
      activeSlideAnimation = ids.length === 1 ? text(effects[0]?.id) || undefined : undefined;
    }
  }

  function previewSelected(effect?: Fields) {
    if (effect?.id == null) return;
    activeSlideAnimation = text(effect.id);
    host.syncRibbon();
    preview.animation(effect);
  }

  return {
    get active() { return activeSlideAnimation },
    select: selectSlideAnimation, write: editSlideAnimation, path: syncSlideMotionPath,
    preview: preview.animation, stop: () => preview.stop('animation'), update: preview.syncControls,
    clear() { activeSlideAnimation = undefined; syncSlideMotionPath() },
    drawMotion, selectionChanged, previewSelected,
  };
}
