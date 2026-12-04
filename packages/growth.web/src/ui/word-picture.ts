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

export function wordPictureRibbon(view: OfficeView, picture: Fields, readOnly: boolean, peers: readonly string[] = []): OfficeTab {
  const tools = view.tools;
  const drawingId = stringValue(picture.drawingId);
  const crop = object(picture.crop);
  const anchor = object(picture.anchor);
  const update = (values: Fields) => ({ kind: 'word.setImageProperties', drawingId, ...values });
  const outline = Array.isArray(object(anchor.polygon).points);
  const wrapModes = [
    ['inline', ['嵌入型', 'In line with text'], { placement: 'inline' }],
    ['square', ['四周型', 'Square'], { wrap: 'square' }],
    ['tight', outline ? ['紧密型', 'Tight'] as const : ['紧密型（矩形轮廓）', 'Tight (rectangular outline)'] as const, { wrap: 'tight' }],
    ['through', outline ? ['穿越型', 'Through'] as const : ['穿越型（矩形轮廓）', 'Through (rectangular outline)'] as const, { wrap: 'through' }],
    ['top-bottom', ['上下型', 'Top and bottom'], { wrap: 'top-bottom' }],
    ['behind', ['衬于文字下方', 'Behind text'], { wrap: 'none', behindText: true }],
    ['front', ['浮于文字上方', 'In front of text'], { wrap: 'none', behindText: false }],
  ] as const;
  const activeWrap = picture.placement !== 'floating' ? 'inline'
    : anchor.wrap === 'none' ? anchor.behindText === true ? 'behind' : 'front' : anchor.wrap;
  const move = (direction: 'forward' | 'backward') => {
    const index = peers.indexOf(drawingId);
    if (readOnly || index < 0 || !peers[index + (direction === 'forward' ? 1 : -1)]) return undefined;
    return { kind: 'word.shiftImageLayer', drawingId, direction, peerIds: peers };
  };
  return { ...tools.tab('picture', ['图片格式', 'Picture format'],
    tools.group(['图片', 'Picture'],
      tools.action(['替换图片', 'Replace picture'], 'image-up', anchor => view.file(['替换图片', 'Replace picture'], anchor,
        pictureTypes, async file => tools.dispatch({ kind: 'word.replaceImage', drawingId, ...fileValues(file) })), { disabled: readOnly }),
      tools.form(['裁剪图片', 'Crop picture'], 'crop', Object.entries(cropLabels).map(([id, label]) => ({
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
      tools.menu(['文字环绕', 'Wrap text'], 'text-wrap', readOnly ? [] : wrapModes.map(([id, label, value]) => ({
        label: tools.label(label), ...(id === activeWrap ? { icon: 'check' } : {}),
        run: () => tools.app.act(() => tools.dispatch(update({ ...(id === 'inline' ? {} : { behindText: false }), ...value }))),
      }))),
      tools.command(['上移一层', 'Bring forward'], 'layers', move('forward')),
      tools.command(['下移一层', 'Send backward'], 'layers', move('backward')))), contextual: true };
}

export function renderWordPicture(picture: Fields, image: HTMLImageElement, edit?: {
  label: string;
  resize: (width: number, height: number) => Promise<void>;
  failed: (error: unknown) => void;
  anchor?: { label: string; at: (x: number, y: number) => HTMLElement | undefined; move: (paragraph: HTMLElement) => Promise<void> };
}): HTMLElement {
  const frame = element('span', 'word-picture');
  const surface = element('span', 'word-picture-surface');
  const width = numeric(picture.width) || 144;
  const height = numeric(picture.height) || 96;
  const size = (w: number, h: number) => {
    frame.style.width = w + 'pt';
    frame.style.height = h + 'pt';
  };
  const baseline = numeric(picture.baseline);
  Object.assign(frame.style, { position: 'relative', display: 'inline-block', verticalAlign: baseline ? baseline + 'pt' : 'baseline' });
  size(width, height);
  const flips = picture.flipH || picture.flipV ? ' scale(' + (picture.flipH ? -1 : 1) + ',' + (picture.flipV ? -1 : 1) + ')' : '';
  Object.assign(surface.style, { position: 'absolute', inset: '0', overflow: 'hidden',
    transform: 'rotate(' + numeric(picture.rotation) + 'deg)' + flips });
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
  if (!edit) return frame;
  frame.tabIndex = 0;
  frame.addEventListener('click', event => event.preventDefault());
  const grip = element('button', 'word-picture-resize');
  grip.type = 'button';
  grip.setAttribute('aria-label', edit.label);
  frame.append(grip);
  let drag: { pointer: number; x: number; y: number; width: number; height: number; scale: number } | undefined;
  grip.addEventListener('pointerdown', event => {
    if (event.button !== 0) return;
    event.preventDefault();
    event.stopPropagation();
    const geometry = frame.getBoundingClientRect();
    drag = { pointer: event.pointerId, x: event.clientX, y: event.clientY, width: geometry.width, height: geometry.height, scale: 1 };
    grip.setPointerCapture(event.pointerId);
  });
  grip.addEventListener('pointermove', event => {
    if (!drag || event.pointerId !== drag.pointer) return;
    const change = ((event.clientX - drag.x) * drag.width + (event.clientY - drag.y) * drag.height)
      / (drag.width ** 2 + drag.height ** 2);
    drag.scale = Math.min(1000 / Math.max(width, height), Math.max(0.04, 1 + change));
    size(width * drag.scale, height * drag.scale);
  });
  grip.addEventListener('pointerup', event => {
    if (!drag || event.pointerId !== drag.pointer) return;
    event.stopPropagation();
    const { scale } = drag;
    drag = undefined;
    if (Math.abs(scale - 1) < 0.002) return;
    void edit.resize(width * scale, height * scale).catch(error => {
      size(width, height);
      edit.failed(error);
    });
  });
  const cancel = () => {
    if (!drag) return;
    drag = undefined;
    size(width, height);
  };
  grip.addEventListener('pointercancel', cancel);
  grip.addEventListener('lostpointercapture', cancel);
  grip.addEventListener('keydown', event => {
    const direction = event.key === 'ArrowRight' || event.key === 'ArrowDown' ? 1
      : event.key === 'ArrowLeft' || event.key === 'ArrowUp' ? -1 : 0;
    if (!direction) return;
    event.preventDefault();
    event.stopPropagation();
    const adjusted = Math.max(4, width + direction * (event.shiftKey ? 12 : 2));
    void edit.resize(adjusted, height * adjusted / width).catch(edit.failed);
  });
  if (edit.anchor) {
    const anchor = edit.anchor;
    const handle = element('button', 'word-picture-anchor-handle');
    handle.type = 'button';
    handle.setAttribute('aria-label', anchor.label);
    handle.append(icon('anchor'));
    frame.append(handle);
    let pointer: number | undefined;
    let destination: HTMLElement | undefined;
    const target = (event: PointerEvent) => {
      destination?.removeAttribute('data-word-anchor-target');
      destination = anchor.at(event.clientX, event.clientY);
      if (destination) destination.dataset.wordAnchorTarget = '';
    };
    const finish = () => {
      pointer = undefined;
      destination?.removeAttribute('data-word-anchor-target');
      destination = undefined;
    };
    handle.addEventListener('pointerdown', event => {
      if (event.button !== 0) return;
      event.preventDefault();
      event.stopPropagation();
      pointer = event.pointerId;
      handle.setPointerCapture(pointer);
    });
    handle.addEventListener('pointermove', event => { if (pointer === event.pointerId) target(event) });
    handle.addEventListener('pointerup', event => {
      if (pointer !== event.pointerId) return;
      event.stopPropagation();
      target(event);
      const landing = destination;
      finish();
      if (landing) void anchor.move(landing).catch(edit.failed);
    });
    handle.addEventListener('pointercancel', finish);
    handle.addEventListener('lostpointercapture', finish);
  }
  return frame;
}
