import { object, type Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import type { SceneBindings } from './slide-scene.js';
import { mountSlideAdjustmentHandles, mountSlideResizeHandles } from './slide-canvas-controls.js';
import { mountSlideMove, mountSlideRotate } from './slide-canvas-geometry.js';
import { mountSlideConnectorHandles } from './slide-connector-controls.js';
import { mountSlidePathPoints, type SlidePathFocus } from './slide-path-point-controls.js';
import { slideTableResizeCommand, slideTableResizeMinimum } from './slide-table-resize.js';

type Target = Parameters<SceneBindings['text']>[0];
type PathTarget = { slideId: unknown; shapeId: string; selection?: SlidePathFocus };
type Canvas = {
  slide: Fields;
  surface: HTMLElement;
  size: { width: number; height: number };
  settings: Fields;
  signal: AbortSignal;
  master: boolean;
};

type Host = {
  app: Workbench;
  slideId(): unknown;
  surface(): HTMLElement | null;
  selection(): readonly string[];
  select(ids: string[], surface: HTMLElement): void;
  pageChoice(): number;
  movementBlocked(): boolean;
  geometryChanged(): void;
  syncRibbon(): void;
  pending(): Promise<void>;
  submit(command: Fields): void;
  apply(command: Fields): Promise<void>;
  dispatch(command: Fields): Promise<void>;
  measure(command: Fields, signal: AbortSignal): Promise<unknown>;
};

// Shape nodes are replaced when a slide is repainted. Path focus belongs to
// the slide and shape, while individual handles live only as long as the node.
export function createSlideGeometryEditing(host: Host) {
  const { app } = host;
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
    const active = matches(host.slideId(), shapeId);
    clear();
    const ids = host.selection();
    if (active || !shapeId || ids.length !== 1 || ids[0] !== shapeId) return;
    const node = find(host.surface(), shapeId);
    const reveal = node && editors.get(node);
    if (!reveal) return;
    path = { slideId: host.slideId(), shapeId };
    reveal();
  }

  function leave(): boolean {
    if (!path) return false;
    const surface = host.surface();
    const node = find(surface, path.shapeId);
    clear();
    (node ?? surface)?.focus({ preventScroll: true });
    host.syncRibbon();
    return true;
  }

  function bindPath(node: HTMLElement, vector: SVGSVGElement, shape: Fields, slideId: unknown, lifetime: AbortSignal) {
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
        selection: target?.selection,
        remember: selection => { if (target) target.selection = selection },
        commit: async change => {
          await host.pending();
          signal.throwIfAborted();
          await host.apply({ kind: 'presentation.editShapePath', slideId, shapeId: shape.id, ...change });
        },
      });
    };
    editors.set(node, reveal);
    if (matches(slideId, shape.id)) reveal();
  }

  function mount(target: Target, canvas: Canvas): (() => void) | undefined {
    const { shape, node, vector, lineShape, axisRatio, paintRotation, rect, geometry, source } = target;
    const { surface, slide, size, settings, signal, master } = canvas;
    const address = { slideId: slide.id, shapeId: shape.id };
    const transform = { kind: 'presentation.setShapeTransform', ...address };
    if (vector && geometry.kind === 'custom' && !object(shape.locks).noEditPoints)
      bindPath(node, vector, shape, slide.id, signal);
    if (!master) {
      mountSlideMove(node, surface, slide, shape, size, settings, signal,
        () => slide.id === host.slideId() ? host.selection() : [],
        ids => { if (slide.id === host.slideId()) host.select(ids, surface) },
        () => Boolean(host.movementBlocked() || node.querySelector('textarea, [data-slide-inline-editor]')
          || node.matches('[data-slide-cropping], [data-slide-point-edit]')),
        host.pageChoice, host.geometryChanged, host.submit);
      if (!shape.groupCompensation && !lineShape) {
        mountSlideRotate(app, node, surface, shape, signal, axisRatio, paintRotation,
          rotation => host.apply({ ...transform, bounds: rect, rotation }));
      }
    }
    if (vector && lineShape) void mountSlideConnectorHandles(app, node, surface, vector, shape, slide, size, signal,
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
    if (path && (ids.length !== 1 || ids[0] !== path.shapeId || host.slideId() !== path.slideId)) clear();
  }

  return { mount, matches, toggle, clear, leave, selectionChanged };
}
