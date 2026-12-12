import { element, icon } from './dom.js';
import { numeric, object, stringValue } from './office-ribbon.js';
import type { Fields, OfficeTab } from './office-ribbon.js';
import type { OfficeView } from './office-workbench.js';

const pictureTypes = ['png', 'jpeg', 'jpg', 'gif'];
const cropLabels = {
  left: ['左侧（%）', 'Left (%)'], top: ['上侧（%）', 'Top (%)'],
  right: ['右侧（%）', 'Right (%)'], bottom: ['下侧（%）', 'Bottom (%)'],
} as const;

type FileData = { name: string; mime: string; base64: string };
type CropSide = keyof typeof cropLabels;
type PictureCrop = Record<CropSide, number>;
export type WordPictureCropActions = {
  active?: string;
  start: (drawingId: string) => void;
  apply: () => void;
  cancel: () => void;
};

export function chooseWordPicture(view: OfficeView, anchor: HTMLElement, target: Fields, contentControl = false): void {
  const caption = contentControl ? ['图片内容控件', 'Picture content control'] as const : ['插入图片', 'Insert picture'] as const;
  view.file(caption, anchor, pictureTypes, async file => {
    const sample = new Image();
    sample.src = 'data:' + file.mime + ';base64,' + file.base64;
    await sample.decode();
    const scale = Math.min(0.75, 260 / sample.naturalWidth, 220 / sample.naturalHeight);
    const command = contentControl ? { kind: 'word.insertContentControl', controlType: 'picture', title: file.name, value: '' } : { kind: 'word.insertImage' };
    await view.tools.dispatch({ ...command, ...target, ...fileValues(file),
      width: sample.naturalWidth * scale, height: sample.naturalHeight * scale });
  });
}

function fileValues({ name, mime, base64 }: FileData): Fields {
  return { fileName: name, mimeType: mime, base64 };
}

export function wordPictureRibbon(view: OfficeView, picture: Fields, readOnly: boolean, peers: readonly string[] = [],
  cropActions?: WordPictureCropActions): OfficeTab {
  const tools = view.tools;
  const drawingId = stringValue(picture.drawingId);
  const crop = object(picture.crop);
  const update = (values: Fields) => ({ kind: 'word.setImageProperties', drawingId, ...values });
  const move = (direction: 'forward' | 'backward') => {
    const index = peers.indexOf(drawingId);
    if (readOnly || index < 0 || !peers[index + (direction === 'forward' ? 1 : -1)]) return undefined;
    return { kind: 'word.shiftImageLayer', drawingId, direction, peerIds: peers };
  };
  if (cropActions?.active === drawingId && !readOnly) {
    return { ...tools.tab('picture', ['图片格式', 'Picture format'], tools.group(['裁剪', 'Crop'],
      tools.primary(tools.action(['应用裁剪', 'Apply crop'], 'check', cropActions.apply)),
      tools.action(['取消裁剪', 'Cancel crop'], 'x', cropActions.cancel),
    )), contextual: true };
  }
  return { ...tools.tab('picture', ['图片格式', 'Picture format'],
    tools.group(['图片', 'Picture'],
      tools.action(['替换图片', 'Replace picture'], 'image-up', anchor => view.file(['替换图片', 'Replace picture'], anchor,
        pictureTypes, async file => tools.dispatch({ kind: 'word.replaceImage', drawingId, ...fileValues(file) })), { disabled: readOnly }),
      cropActions && tools.action(['裁剪图片', 'Crop picture'], 'crop', () => cropActions.start(drawingId), { disabled: readOnly }),
      tools.form(cropActions ? ['裁剪数值', 'Crop values'] : ['裁剪图片', 'Crop picture'], 'ruler', Object.entries(cropLabels).map(([id, label]) => ({
        id, label, type: 'number', value: String(numeric(crop[id])),
      })), readOnly ? undefined : values => update({
        crop: Object.fromEntries(Object.keys(cropLabels).map(side => [side, Number(values[side])])),
      })),
      tools.form(['旋转图片', 'Rotate picture'], 'rotate-cw', [
        { id: 'rotation', label: ['角度（°）', 'Angle (°)'], type: 'number', value: String(numeric(picture.rotation)) },
      ], readOnly ? undefined : values => update({ rotation: Number(values.rotation) })),
      tools.form(['替代文本', 'Alternative text'], 'text', [
        { id: 'alt', label: ['图片说明', 'Image description'], type: 'textarea', value: stringValue(picture.alt) },
      ], readOnly ? undefined : values => update({ alt: values.alt ?? '' }))),
    tools.group(['排列', 'Arrange'],
      tools.menu(['文字环绕', 'Wrap text'], 'text-wrap', readOnly ? [] : wordPictureWrapActions(view, picture, false)),
      tools.command(['上移一层', 'Bring forward'], 'layers', move('forward')),
      tools.command(['下移一层', 'Send backward'], 'layers', move('backward')))), contextual: true };
}

export function wordPictureWrapActions(view: OfficeView, picture: Fields, radio: boolean) {
  const tools = view.tools;
  const anchor = object(picture.anchor);
  const outline = Array.isArray(object(anchor.polygon).points);
  const modes = [
    ['inline', ['嵌入型', 'In line with text'], { placement: 'inline' }],
    ['square', ['四周型', 'Square'], { wrap: 'square' }],
    ['tight', outline ? ['紧密型', 'Tight'] as const : ['紧密型（矩形轮廓）', 'Tight (rectangular outline)'] as const, { wrap: 'tight' }],
    ['through', outline ? ['穿越型', 'Through'] as const : ['穿越型（矩形轮廓）', 'Through (rectangular outline)'] as const, { wrap: 'through' }],
    ['top-bottom', ['上下型', 'Top and bottom'], { wrap: 'top-bottom' }],
    ['behind', ['衬于文字下方', 'Behind text'], { wrap: 'none', behindText: true }],
    ['front', ['浮于文字上方', 'In front of text'], { wrap: 'none', behindText: false }],
  ] as const;
  const active = picture.placement !== 'floating' ? 'inline'
    : anchor.wrap === 'none' ? anchor.behindText === true ? 'behind' : 'front' : anchor.wrap;
  const icons = { inline: 'align-left', square: 'square', tight: 'text-wrap', through: 'layers',
    'top-bottom': 'arrow-up-down', behind: 'image', front: 'bring-to-front' };
  const drawingId = stringValue(picture.drawingId);
  return modes.map(([id, label, value]) => ({
    label: tools.label(label), icon: !radio && active === id ? 'check' : icons[id], ...(radio ? { checked: active === id } : {}),
    ...(radio && view.previewWordWrap ? { preview: (show: boolean) =>
      view.previewWordWrap?.(drawingId, show ? 'wrap' in value ? value.wrap : 'none' : undefined) } : {}),
    run: () => tools.app.act(() => tools.dispatch({ kind: 'word.setImageProperties', drawingId: picture.drawingId,
      ...(id === 'inline' ? {} : { behindText: false }), ...value })),
  }));
}

function pictureTransform(picture: Fields): string {
  const flips = picture.flipH || picture.flipV ? ' scale(' + (picture.flipH ? -1 : 1) + ',' + (picture.flipV ? -1 : 1) + ')' : '';
  return 'rotate(' + numeric(picture.rotation) + 'deg)' + flips;
}

const cropHandles = [
  ['left', 'top', ['左上裁剪', 'Crop top left']], [null, 'top', ['向下裁剪', 'Crop top']],
  ['right', 'top', ['右上裁剪', 'Crop top right']], ['right', null, ['向左裁剪', 'Crop right']],
  ['right', 'bottom', ['右下裁剪', 'Crop bottom']], [null, 'bottom', ['向上裁剪', 'Crop bottom']],
  ['left', 'bottom', ['左下裁剪', 'Crop bottom left']], ['left', null, ['向右裁剪', 'Crop left']],
] as const;

export function wordPictureCrop(frame: HTMLElement, picture: Fields, local: (caption: readonly [string, string]) => string) {
  const original = frame.querySelector<HTMLImageElement>('.word-picture-surface > img');
  if (!original) return;
  const authored = object(picture.crop);
  const initial: PictureCrop = { left: numeric(authored.left), top: numeric(authored.top),
    right: numeric(authored.right), bottom: numeric(authored.bottom) };
  const width = numeric(picture.width) || 144;
  const height = numeric(picture.height) || 96;
  const visible = (crop: PictureCrop) => ({ width: 100 - crop.left - crop.right, height: 100 - crop.top - crop.bottom });
  const previous = visible(initial);
  if (previous.width <= 0 || previous.height <= 0) return;

  const origin = { x: Math.min(0, initial.left), y: Math.min(0, initial.top) };
  const bounds = { width: 100 - Math.min(0, initial.right) - origin.x, height: 100 - Math.min(0, initial.bottom) - origin.y };
  const stage = element('span', 'word-picture-crop-stage');
  const ratios = { x: bounds.width / previous.width, y: bounds.height / previous.height };
  const fit = Math.max(ratios.x, ratios.y);
  const stageSize = { x: ratios.x / fit, y: ratios.y / fit };
  Object.assign(stage.style, {
    left: 50 * (1 - stageSize.x) + '%', top: 50 * (1 - stageSize.y) + '%',
    width: 100 * stageSize.x + '%', height: 100 * stageSize.y + '%', transform: pictureTransform(picture),
  });
  const source = original.cloneNode() as HTMLImageElement;
  source.alt = '';
  Object.assign(source.style, { width: 10000 / bounds.width + '%', height: 10000 / bounds.height + '%',
    left: -100 * origin.x / bounds.width + '%', top: -100 * origin.y / bounds.height + '%' });
  const box = element('span', 'word-picture-crop-box');
  stage.append(source, box);
  frame.append(stage);
  frame.dataset.wordCropping = '';
  const plane = frame.closest<HTMLElement>('[data-word-float-plane="behind"]');
  if (plane) plane.dataset.wordCropping = '';
  let crop = { ...initial };
  const paint = () => {
    const extent = visible(crop);
    Object.assign(box.style, { left: 100 * (crop.left - origin.x) / bounds.width + '%', top: 100 * (crop.top - origin.y) / bounds.height + '%',
      width: 100 * extent.width / bounds.width + '%', height: 100 * extent.height / bounds.height + '%' });
  };
  paint();
  const angle = numeric(picture.rotation) * Math.PI / 180;
  const cosine = Math.cos(angle), sine = Math.sin(angle);
  const clamp = (value: number, min: number, max: number) => Math.min(max, Math.max(min, value));
  function adjust(horizontal: 'left' | 'right' | null, vertical: 'top' | 'bottom' | null,
    base: PictureCrop, dx: number, dy: number, frameWidth: number, frameHeight: number): void {
    const x = (cosine * dx + sine * dy) / (frameWidth * stageSize.x) * bounds.width * (picture.flipH ? -1 : 1);
    const y = (-sine * dx + cosine * dy) / (frameHeight * stageSize.y) * bounds.height * (picture.flipV ? -1 : 1);
    if (!horizontal && !vertical) {
      const shiftX = clamp(-x, origin.x - base.left, base.right - Math.min(0, initial.right));
      const shiftY = clamp(-y, origin.y - base.top, base.bottom - Math.min(0, initial.bottom));
      crop = { left: base.left + shiftX, right: base.right - shiftX, top: base.top + shiftY, bottom: base.bottom - shiftY };
    }
    if (horizontal) {
      const opposite = horizontal === 'left' ? 'right' : 'left';
      crop[horizontal] = clamp(base[horizontal] + (horizontal === 'left' ? x : -x), Math.min(0, initial[horizontal]),
        Math.min(100, 100 - base[opposite] - Math.min(1, previous.width)));
    }
    if (vertical) {
      const opposite = vertical === 'top' ? 'bottom' : 'top';
      crop[vertical] = clamp(base[vertical] + (vertical === 'top' ? y : -y), Math.min(0, initial[vertical]),
        Math.min(100, 100 - base[opposite] - Math.min(1, previous.height)));
    }
    paint();
  }
  const lifetime = new AbortController();
  function bindCropDrag(handle: HTMLElement, horizontal: 'left' | 'right' | null, vertical: 'top' | 'bottom' | null): void {
    let drag: { id: number; x: number; y: number; crop: PictureCrop } | undefined;
    let frameRequest = 0;
    handle.addEventListener('pointerdown', event => {
      if (event.button !== 0) return;
      event.preventDefault();
      event.stopPropagation();
      drag = { id: event.pointerId, x: event.clientX, y: event.clientY, crop: { ...crop } };
      handle.setPointerCapture(event.pointerId);
    });
    const move = (event: PointerEvent) => {
      if (drag?.id !== event.pointerId) return;
      const geometry = frame.getBoundingClientRect();
      if (geometry.width > 0 && geometry.height > 0) adjust(horizontal, vertical, drag.crop,
        event.clientX - drag.x, event.clientY - drag.y, geometry.width, geometry.height);
    };
    function cancelFrame(): void {
      cancelAnimationFrame(frameRequest);
      frameRequest = 0;
    }
    handle.addEventListener('pointermove', event => {
      if (drag?.id !== event.pointerId) return;
      cancelFrame();
      frameRequest = requestAnimationFrame(() => { frameRequest = 0; move(event) });
    });
    handle.addEventListener('pointerup', event => {
      if (drag?.id !== event.pointerId) return;
      cancelFrame();
      event.stopPropagation();
      move(event);
      drag = undefined;
    });
    const cancel = () => {
      if (!drag) return;
      cancelFrame();
      const { id } = drag;
      crop = drag.crop;
      drag = undefined;
      if (handle.hasPointerCapture(id)) handle.releasePointerCapture(id);
      paint();
    };
    handle.addEventListener('pointercancel', cancel);
    handle.addEventListener('lostpointercapture', cancel);
    window.addEventListener('blur', cancel, { signal: lifetime.signal });
    lifetime.signal.addEventListener('abort', cancel, { once: true });
    handle.addEventListener('keydown', event => {
      const dx = event.key === 'ArrowRight' ? 1 : event.key === 'ArrowLeft' ? -1 : 0;
      const dy = event.key === 'ArrowDown' ? 1 : event.key === 'ArrowUp' ? -1 : 0;
      if (!dx && !dy) return;
      event.preventDefault();
      event.stopPropagation();
      const geometry = frame.getBoundingClientRect();
      const step = event.shiftKey ? 10 : 2;
      if (geometry.width > 0 && geometry.height > 0) adjust(horizontal, vertical, { ...crop }, dx * step, dy * step, geometry.width, geometry.height);
    });
  }
  const pan = element('button', 'word-picture-crop-pan');
  pan.type = 'button';
  pan.setAttribute('aria-label', local(['移动裁剪范围', 'Pan crop']));
  box.append(pan);
  bindCropDrag(pan, null, null);
  for (const [horizontal, vertical, caption] of cropHandles) {
    const handle = element('button', 'word-picture-crop-handle');
    handle.type = 'button';
    handle.dataset.wordCropHandle = [vertical, horizontal].filter(Boolean).join('-');
    handle.setAttribute('aria-label', local(caption));
    box.append(handle);
    bindCropDrag(handle, horizontal, vertical);
  }
  return {
    close() {
      lifetime.abort();
      stage.remove();
      delete frame.dataset.wordCropping;
      if (plane) delete plane.dataset.wordCropping;
    },
    change() {
      const cropValues = Object.fromEntries(Object.entries(crop).map(([side, value]) => [side, Math.round(value * 1000) / 1000])) as PictureCrop;
      if ((Object.keys(initial) as CropSide[]).every(side => Math.abs(initial[side] - cropValues[side]) < .001)) return;
      const extent = visible(cropValues);
      const nextWidth = width * extent.width / previous.width;
      const nextHeight = height * extent.height / previous.height;
      const scale = Math.min(1, 10_000 / Math.max(nextWidth, nextHeight));
      return { crop: cropValues, width: nextWidth * scale, height: nextHeight * scale };
    },
  };
}

export type WordDrawingControls = {
  label: string;
  resize?: (width: number, height: number, displacement?: { x: number; y: number; centered: boolean }) => Promise<void>;
  floating?: boolean;
  rotatedFrame?: boolean;
  rotationLabel: string;
  rotate?: (rotation: number) => Promise<void>;
  signal?: AbortSignal;
  failed: (error: unknown) => void;
  layout?: { label: string; open: (anchor: HTMLElement) => void };
  anchor?: { label: string; locked: boolean; at: (x: number, y: number) => HTMLElement | undefined; move: (paragraph: HTMLElement) => Promise<void> };
};

export function renderWordPicture(picture: Fields, image: HTMLImageElement, edit?: WordDrawingControls): HTMLElement {
  const frame = element('span', 'word-picture');
  const surface = element('span', 'word-picture-surface');
  const width = numeric(picture.width) || 144;
  const height = numeric(picture.height) || 96;
  const baseline = numeric(picture.baseline);
  Object.assign(frame.style, { position: 'relative', display: 'inline-block', verticalAlign: baseline ? baseline + 'pt' : 'baseline',
    width: width + 'pt', height: height + 'pt' });
  Object.assign(surface.style, { position: 'absolute', inset: '0', overflow: 'hidden', transform: pictureTransform(picture) });
  const crop = object(picture.crop);
  const left = numeric(crop.left);
  const top = numeric(crop.top);
  const horizontal = 100 - left - numeric(crop.right);
  const vertical = 100 - top - numeric(crop.bottom);
  Object.assign(image.style, { position: 'absolute', maxWidth: 'none', maxHeight: 'none', margin: '0', objectFit: 'fill',
    width: horizontal > 0 ? 10_000 / horizontal + '%' : '100%',
    height: vertical > 0 ? 10_000 / vertical + '%' : '100%',
    left: horizontal > 0 ? -100 * left / horizontal + '%' : '0',
    top: vertical > 0 ? -100 * top / vertical + '%' : '0',
  });
  image.alt = stringValue(picture.alt);
  image.draggable = false;
  surface.append(image);
  frame.append(surface);
  if (edit) {
    frame.contentEditable = 'false';
    frame.tabIndex = 0;
    frame.setAttribute('role', 'group');
    frame.setAttribute('aria-label', image.alt || stringValue(picture.name) || edit.label);
    frame.addEventListener('click', event => event.preventDefault());
    mountWordDrawingControls(frame, surface, picture, width, height, edit);
  }
  return frame;
}

export function mountWordDrawingControls(frame: HTMLElement, surface: HTMLElement, drawing: Fields,
  width: number, height: number, edit: WordDrawingControls): void {
  const size = (w: number, h: number) => {
    frame.style.width = w + 'pt';
    frame.style.height = h + 'pt';
  };
  const controls = element('span', 'word-picture-handles');
  const rotation = numeric(drawing.rotation);
  const angle = rotation * Math.PI / 180;
  const cosine = Math.cos(angle), sine = Math.sin(angle);
  const flipX = edit.rotatedFrame && drawing.flipH ? -1 : 1;
  const flipY = edit.rotatedFrame && drawing.flipV ? -1 : 1;
  if (!edit.rotatedFrame) controls.style.transform = 'rotate(' + rotation + 'deg)';
  controls.contentEditable = 'false';
  frame.append(controls);
  if (edit.layout) {
    const { label, open } = edit.layout;
    const layout = element('button', 'word-picture-layout-handle');
    layout.type = 'button';
    layout.setAttribute('aria-label', label);
    layout.setAttribute('aria-haspopup', 'menu');
    layout.append(icon('text-wrap'));
    layout.addEventListener('pointerdown', event => { event.preventDefault(); event.stopPropagation() });
    layout.addEventListener('click', event => { event.stopPropagation(); open(layout) });
    frame.append(layout);
  }
  function dragHandle(handle: HTMLButtonElement, preview: (event: PointerEvent, start: PointerEvent, bounds: DOMRect) => void,
    commit: () => Promise<void>, reset: () => void): void {
    handle.addEventListener('pointerdown', start => {
      if (start.button !== 0) return;
      start.preventDefault();
      start.stopPropagation();
      const gesture = new AbortController();
      const signal = gesture.signal;
      const bounds = frame.getBoundingClientRect();
      let moved = false;
      let frameRequest = 0;
      let latest: PointerEvent | undefined;
      const stop = () => {
        cancelAnimationFrame(frameRequest);
        gesture.abort();
        if (handle.hasPointerCapture(start.pointerId)) handle.releasePointerCapture(start.pointerId);
      };
      const abort = () => { stop(); if (moved) reset() };
      edit?.signal?.addEventListener('abort', abort, { once: true, signal });
      window.addEventListener('pointermove', event => {
        if (event.pointerId !== start.pointerId) return;
        if (!moved) {
          if (Math.hypot(event.clientX - start.clientX, event.clientY - start.clientY) < 4) return;
          moved = true;
          handle.setPointerCapture(start.pointerId);
        }
        event.preventDefault();
        event.stopPropagation();
        latest = event;
        if (!frameRequest) frameRequest = requestAnimationFrame(() => {
          frameRequest = 0;
          if (latest) preview(latest, start, bounds);
        });
      }, { signal, capture: true });
      window.addEventListener('pointerup', event => {
        if (event.pointerId !== start.pointerId) return;
        event.stopPropagation();
        if (moved) preview(event, start, bounds);
        stop();
        if (moved) void commit().catch(error => { reset(); edit?.failed(error) });
      }, { signal, capture: true });
      for (const type of ['pointercancel', 'lostpointercapture'] as const) handle.addEventListener(type, abort, { signal });
      window.addEventListener('blur', abort, { signal });
      window.addEventListener('keydown', event => {
        if (event.key !== 'Escape' || event.isComposing) return;
        event.preventDefault();
        event.stopPropagation();
        abort();
      }, { signal, capture: true });
    });
  }
  const gripDirections = [[1, 1], [1, 0], [1, -1], [0, -1], [-1, -1], [-1, 0], [-1, 1], [0, 1]] as const;
  const resizeGrips: { grip: HTMLButtonElement; x: number; y: number }[] = [];
  const paintResizeCursors = (degrees: number) => {
    for (const { grip, x, y } of resizeGrips) {
      const direction = Math.round((Math.atan2(y * flipY, x * flipX) + degrees * Math.PI / 180) / (Math.PI / 4));
      grip.style.cursor = ['ew-resize', 'nwse-resize', 'ns-resize', 'nesw-resize'][(direction % 4 + 4) % 4]!;
    }
  };
  const dimension = (value: number) => Math.max(4, Math.min(1000, value));
  const resize = edit.resize;
  if (resize) for (const [x, y] of gripDirections) {
    const grip = element('button', 'word-picture-resize');
    grip.type = 'button';
    grip.style.left = 50 * (1 + x) + '%';
    grip.style.top = 50 * (1 + y) + '%';
    grip.dataset.wordResize = x + ',' + y;
    resizeGrips.push({ grip, x, y });
    const location = (y < 0 ? '↑' : y > 0 ? '↓' : '') + (x < 0 ? '←' : x > 0 ? '→' : '');
    grip.setAttribute('aria-label', x === 1 && y === 1 ? edit.label : edit.label + ' ' + location);
    controls.append(grip);
    let nextWidth = width, nextHeight = height;
    let displacement: { x: number; y: number; centered: boolean } | undefined;
    dragHandle(grip, (event, start, bounds) => {
      const page = frame.closest<HTMLElement>('.office-page');
      const scale = page?.offsetWidth ? page.getBoundingClientRect().width / page.offsetWidth : bounds.width / (width * 4 / 3);
      const dx = (event.clientX - start.clientX) / scale * .75;
      const dy = (event.clientY - start.clientY) / scale * .75;
      const centered = edit.floating === true && (event.ctrlKey || event.metaKey);
      const factor = centered ? 2 : 1;
      const dw = x * flipX * (cosine * dx + sine * dy) * factor;
      const dh = y * flipY * (-sine * dx + cosine * dy) * factor;
      if (x && y && !event.altKey || event.shiftKey) {
        const ratio = 1 + (dw * width + dh * height) / (width ** 2 + height ** 2);
        const bounded = Math.max(4 / Math.min(width, height), Math.min(1000 / Math.max(width, height), ratio));
        nextWidth = width * bounded;
        nextHeight = height * bounded;
      } else {
        nextWidth = dimension(width + dw);
        nextHeight = dimension(height + dh);
      }
      size(nextWidth, nextHeight);
      if (edit.floating) {
        const halfWidth = (nextWidth - width) / 2, halfHeight = (nextHeight - height) / 2;
        const centerX = centered ? 0 : cosine * x * flipX * halfWidth - sine * y * flipY * halfHeight;
        const centerY = centered ? 0 : sine * x * flipX * halfWidth + cosine * y * flipY * halfHeight;
        displacement = { x: centerX - halfWidth, y: centerY - halfHeight, centered };
        frame.style.translate = displacement.x + 'pt ' + displacement.y + 'pt';
      }
    }, () => Math.abs(width - nextWidth) + Math.abs(height - nextHeight) >= .1
      ? resize(nextWidth, nextHeight, displacement) : Promise.resolve(), () => {
      frame.style.removeProperty('translate');
      size(width, height);
    });
    grip.addEventListener('keydown', event => {
      const direction = event.key === 'ArrowRight' || event.key === 'ArrowDown' ? 1
        : event.key === 'ArrowLeft' || event.key === 'ArrowUp' ? -1 : 0;
      if (!direction) return;
      event.preventDefault();
      event.stopPropagation();
      const step = direction * (event.shiftKey ? 12 : 2);
      void resize(dimension(width + step * Math.abs(x)), dimension(height + step * Math.abs(y))).catch(edit.failed);
    });
  }
  paintResizeCursors(rotation);
  const rotate = edit.rotate;
  if (rotate) {
    const rotationGrip = element('button', 'word-picture-rotate');
    rotationGrip.type = 'button';
    rotationGrip.setAttribute('aria-label', edit.rotationLabel);
    rotationGrip.append(icon('rotate-cw'));
    const angleValue = element('span', 'word-table-resize-value word-picture-angle-value');
    angleValue.hidden = true;
    angleValue.setAttribute('aria-hidden', 'true');
    controls.append(rotationGrip, angleValue);
    let nextAngle = rotation;
    const paintAngle = (angle: number) => {
      surface.style.transform = pictureTransform({ ...drawing, rotation: angle });
      if (!edit.rotatedFrame) controls.style.transform = 'rotate(' + angle + 'deg)';
      paintResizeCursors(angle);
    };
    dragHandle(rotationGrip, (event, start, bounds) => {
      const x = bounds.left + bounds.width / 2, y = bounds.top + bounds.height / 2;
      const delta = Math.atan2(event.clientY - y, event.clientX - x) - Math.atan2(start.clientY - y, start.clientX - x);
      const updated = (rotation + delta * 180 / Math.PI + 720) % 360;
      nextAngle = event.shiftKey ? Math.round(updated / 15) * 15 % 360 : updated;
      paintAngle(nextAngle);
      angleValue.textContent = Number(nextAngle.toFixed(1)) + '°';
      angleValue.style.rotate = -nextAngle + 'deg';
      angleValue.hidden = false;
    }, async () => {
      angleValue.hidden = true;
      if (Math.abs(nextAngle - rotation) >= .01) await rotate(nextAngle);
    }, () => {
      angleValue.hidden = true;
      paintAngle(rotation);
    });
  }
  if (edit.anchor) {
    const anchor = edit.anchor;
    const handle = element('button', 'word-picture-anchor-handle');
    handle.type = 'button';
    handle.setAttribute('aria-label', anchor.label);
    handle.title = anchor.label;
    handle.disabled = anchor.locked;
    handle.append(icon(anchor.locked ? 'lock' : 'anchor'));
    frame.append(handle);
    let destination: HTMLElement | undefined;
    const clearTarget = () => {
      destination?.removeAttribute('data-word-anchor-target');
      destination = undefined;
    };
    if (!anchor.locked) dragHandle(handle, event => {
      clearTarget();
      destination = anchor.at(event.clientX, event.clientY);
      if (destination) destination.dataset.wordAnchorTarget = '';
    }, async () => {
      const landing = destination;
      clearTarget();
      if (landing) await anchor.move(landing);
    }, clearTarget);
  }
}
