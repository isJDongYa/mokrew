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
import { readShapeBounds } from './slide-inputs.js';
import type { SlideCommand } from './slide-command.js';
import { stringValue, optionalField, object, type Fields } from '@mokrew/contracts/field-values';
import type { SlideEditorCursor } from './slide-editor-host.js';
import type { SceneBindings } from './slide-scene.js';
import { mountSlideAdjustmentHandles, mountSlideResizeHandles } from './slide-canvas-controls.js';
import { mountSlideMove, mountSlideRotate } from './slide-canvas-geometry.js';
import type { SlideDrawingLocations } from './slide-selection-transform.js';
import { mountSlideConnectorHandles } from './slide-connector-controls.js';
import { mountSlidePathPoints, type SlidePathFocus } from './slide-path-point-controls.js';
import { slideTableResizeCommand, slideTableResizeMinimum } from './slide-table-resize.js';

type Target = Parameters<SceneBindings['text']>[0];
type PathTarget = { slideId: string; shapeId: string; selection?: SlidePathFocus };
type Canvas = {
  drawings: SlideDrawingLocations;
  slide: Fields;
  surface: HTMLElement;
  size: { width: number; height: number };
  settings: Fields;
  signal: AbortSignal;
  master: boolean;
};

type Host = {
  select(ids: string[], surface: HTMLElement): void;
  movementBlocked(): boolean;
  geometryChanged(): void;
  syncRibbon(): void;
  submit(command: SlideCommand): void;
  dispatch(command: SlideCommand): Promise<void>;
  measure(command: SlideCommand, signal: AbortSignal): Promise<unknown>;
};

// Shape nodes are replaced when a slide is repainted. Path focus belongs to
// the slide and shape, while individual handles live only as long as the node.
export function createSlideGeometryEditing(cursor: SlideEditorCursor, host: Host) {
  const { app, currentSlide, currentSlideSurface } = cursor;
  const editors = new WeakMap<HTMLElement, () => void>();
  let path: PathTarget | undefined;
  let controls: AbortController | undefined;

  function matches(slideId: unknown, shapeId: unknown): boolean {
    return !!path && path.slideId === slideId && path.shapeId === shapeId;
  }

  function clear(): void {
    controls?.abort();
    path = undefined;
  }

  function find(surface: HTMLElement | null, id: string) {
    return surface?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(id) + '"]');
  }

  function toggle(shapeId: string): void {
    const active = matches(currentSlide().id, shapeId);
    clear();
    const ids = cursor.shapes;
    if (active || !shapeId || ids.length !== 1 || ids[0] !== shapeId) return;
    const node = find(currentSlideSurface(), shapeId);
    const reveal = node && editors.get(node);
    if (!reveal) return;
    path = { slideId: stringValue(currentSlide().id), shapeId };
    reveal();
  }

  function leave(): boolean {
    if (!path) return false;
    const surface = currentSlideSurface();
    const node = find(surface, path.shapeId);
    clear();
    (node ?? surface)?.focus({ preventScroll: true });
    host.syncRibbon();
    return true;
  }

  function bindPath(node: HTMLElement, vector: SVGSVGElement, shape: Fields, slideId: string, lifetime: AbortSignal) {
    const reveal = () => {
      if (lifetime.aborted || !matches(slideId, shape.id)) return;
      controls?.abort();
      const owner = new AbortController();
      controls = owner;
      const signal = AbortSignal.any([lifetime, owner.signal]);
      node.dataset.slidePointEdit = '';
      signal.addEventListener('abort', () => {
        delete node.dataset.slidePointEdit;
        if (controls === owner) controls = undefined;
      }, { once: true });
      const target = path;
      mountSlidePathPoints(app, node, vector, shape, signal, {
        ...optionalField('selection', target?.selection),
        remember: selection => { if (target) target.selection = selection },
        commit: async change => {
          await cursor.pendingMutation;
          signal.throwIfAborted();
          await cursor.edit({ kind: 'presentation.editShapePath', slideId, shapeId: stringValue(shape.id), ...change });
        },
      });
    };
    editors.set(node, reveal);
    if (matches(slideId, shape.id)) reveal();
  }

  function mount(target: Target, canvas: Canvas): (() => void) | undefined {
    const { shape, node, vector, lineShape, axisRatio, paintRotation, rect, geometry, source } = target;
    const { surface, slide, size, settings, signal, master } = canvas;
    const address = { slideId: stringValue(slide.id), shapeId: stringValue(shape.id) };
    const transform = { kind: 'presentation.setShapeTransform', ...address };
    if (vector && geometry.kind === 'custom' && !object(shape.locks).noEditPoints)
      bindPath(node, vector, shape, stringValue(slide.id), signal);
    if (!master) {
      mountSlideMove(node, surface, slide, shape, size, settings, signal,
        () => slide.id === currentSlide().id ? cursor.shapes : [],
        ids => { if (slide.id === currentSlide().id) host.select(ids, surface) },
        () => Boolean(host.movementBlocked() || node.querySelector('textarea, [data-slide-inline-editor]')
          || node.matches('[data-slide-cropping], [data-slide-point-edit]')),
        () => cursor.pageChoice, host.geometryChanged, host.submit);
      if (!shape.groupCompensation && !lineShape) {
        mountSlideRotate(app, node, surface, shape, signal, axisRatio, paintRotation,
          rotation => cursor.edit({ ...transform, bounds: readShapeBounds(rect), rotation }));
      }
    }
    if (vector && lineShape) void mountSlideConnectorHandles(app, node, surface, vector, shape, canvas.drawings, size, signal,
      edit => host.submit({ ...edit, ...address }));
    if (vector) void mountSlideAdjustmentHandles(app, node, vector, shape, signal, (handle, values) =>
      host.submit({ kind: 'presentation.setShapeAdjustment', ...address, handle, values }));
    if (shape.groupCompensation || lineShape) return;
    const table = shape.type === 'table';
    const frame = source === 'slide' && typeof shape.id === 'string' && object(slide.textFrames)[shape.id];
    return mountSlideResizeHandles(app, node, surface, shape, signal,
      resize => host.dispatch(table ? slideTableResizeCommand(slide, shape, resize.bounds) : { ...transform, ...resize }),
      table ? { minimum: () => slideTableResizeMinimum(node, shape),
        label: ['按比例分配行列，文字保持原字号', 'Scale rows and columns proportionally and keep the text size'] } : undefined,
      frame ? (bounds, abort) => host.measure({ ...transform, bounds }, abort) : undefined);
  }

  function selectionChanged(ids: readonly string[]): void {
    if (path && (ids.length !== 1 || ids[0] !== path.shapeId || currentSlide().id !== path.slideId)) clear();
  }

  return { mount, matches, toggle, clear, leave, selectionChanged };
}
