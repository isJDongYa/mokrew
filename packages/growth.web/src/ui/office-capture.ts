import { button, element, field, input } from './dom.js';
import { officeLabel } from './office-ribbon.js';
import type { Caption } from './office-ribbon.js';
import type { Workbench } from './web.js';

type Point = { x: number; y: number };
export type CaptureShape = 'rect' | 'ellipse' | 'rounded' | 'free';
type CaptureRect = { x: number; y: number; width: number; height: number };
type Mode = 'crop' | 'text' | 'arrow' | 'rectangle' | 'pen' | 'pixelate';
type Mark = { kind: 'text'; point: Point; text: string }
  | { kind: 'arrow' | 'rectangle' | 'pixelate'; a: Point; b: Point } | { kind: 'pen'; points: Point[] };
type CaptureOptions = {
  word?: {shape:CaptureShape; readText:boolean; cancel:()=>void};
  source: Blob; signal: AbortSignal; insert: (png: Blob, region: CaptureRect) => Promise<void>;
  insertText: (value: string) => Promise<void>; save: (png: Blob) => void; recognize: (png: Blob, signal: AbortSignal) => Promise<string> };

const drawingColor = '#c92645';
const tools: { name: Mode; label: Caption; icon: string }[] = [
  { name: 'crop', label: ['截图选区', 'Capture region'], icon: 'crop' },
  { name: 'text', label: ['截图文字', 'Screenshot text'], icon: 'type' },
  { name: 'arrow', label: ['截图箭头', 'Screenshot arrow'], icon: 'arrow-up-right' },
  { name: 'rectangle', label: ['截图方框', 'Screenshot rectangle'], icon: 'square' },
  { name: 'pen', label: ['截图画笔', 'Screenshot pen'], icon: 'pen-line' },
  { name: 'pixelate', label: ['截图像素化', 'Pixelate screenshot'], icon: 'grid-2x2' },
];

export async function openOfficeCapture(app: Workbench, options: CaptureOptions): Promise<void> {
  const bitmap = await createImageBitmap(options.source);
  if (options.signal.aborted) { bitmap.close(); return }
  const dialog = element('dialog', 'office-capture-dialog');
  const name = officeLabel(app, options.word ? ['屏幕截图','Screen capture'] : ['幻灯片截图', 'Slide screenshot']);
  let inserted = false;
  dialog.setAttribute('aria-label', name);
  const local = (caption: Caption) => officeLabel(app, caption);
  const close = () => dialog.close();
  const controller = new AbortController();
  const signal = AbortSignal.any([controller.signal, options.signal]);
  const header = element('header', 'office-capture-header');
  header.append(element('strong', '', name), button(app.tr('close'), close, 'x'));
  const ribbon = element('div', 'office-capture-tools');
  const frame = element('div', 'office-capture-frame');
  const rendered = element('canvas', 'office-capture-canvas');
  rendered.width = bitmap.width;
  rendered.height = bitmap.height;
  rendered.setAttribute('aria-label', local(['截图画布', 'Screenshot canvas']));
  frame.append(rendered);
  const context = rendered.getContext('2d');
  if (!context) { bitmap.close(); throw new Error('Screenshot canvas is unavailable') }
  const rect: CaptureRect = { x: 0, y: 0, width: bitmap.width, height: bitmap.height };
  let crop = rect;
  let mode: Mode = 'crop';
  const shape = element('select');
  shape.setAttribute('aria-label', local(['截图形状', 'Capture shape']));
  for (const [value, caption] of [['rect', ['矩形', 'Rectangle']], ['ellipse', ['椭圆', 'Ellipse']],
    ['rounded', ['圆角矩形', 'Rounded rectangle']], ['free', ['自定义区域', 'Freeform']]] as const) {
    shape.add(new Option(local(caption), value));
  }
  if(options.word)shape.value=options.word.shape;
  let outline: Point[] = [];
  let activeOutline: Point[] | undefined;
  const boundary = (box: CaptureRect, points: Point[]) => {
    const path = new Path2D();
    const { x, y, width, height } = box;
    if (shape.value === 'ellipse') path.ellipse(x + width / 2, y + height / 2, width / 2, height / 2, 0, 0, Math.PI * 2);
    else if (shape.value === 'rounded') path.roundRect(x, y, width, height, Math.min(width, height) / 6);
    else if (shape.value === 'free' && points.length) {
      path.moveTo(points[0]!.x, points[0]!.y);
      for (const p of points) path.lineTo(p.x, p.y);
      path.closePath();
    } else path.rect(x, y, width, height);
    return path;
  };
  const changes: Mark[] = [];
  let preview: Mark | undefined;
  let selection: CaptureRect | undefined;
  const text = input(local(['请输入要标注的文字', 'Enter annotation text']));
  text.setAttribute('aria-label', local(['截图标注文字', 'Screenshot annotation text']));
  text.maxLength = 250;
  text.hidden = true;
  const ocr = element('textarea', 'office-capture-ocr');
  ocr.hidden = true;
  ocr.rows = 4;
  ocr.setAttribute('aria-label', local(['可校对的识别文字', 'Editable recognized text']));
  const status = element('div', 'office-capture-status');
  status.setAttribute('role', 'status');

  const redraw = () => {
    context.clearRect(0, 0, bitmap.width, bitmap.height);
    context.drawImage(bitmap, 0, 0);
    for (const operation of changes) paintMark(context, operation);
    if (preview) paintMark(context, preview);
    const box = selection ?? crop;
    context.save();
    context.fillStyle = '#18213788';
    const mask = boundary(box, activeOutline ?? outline);
    const shade = new Path2D(mask);
    shade.rect(0, 0, bitmap.width, bitmap.height);
    context.fill(shade, 'evenodd');
    if (selection || crop !== rect || shape.value !== 'rect') {
      context.strokeStyle = '#438af8';
      context.lineWidth = 2;
      context.setLineDash([8, 5]);
      context.stroke(mask);
    }
    context.restore();
    undo.disabled = !changes.length;
    const empty = options.word && crop === rect || shape.value === 'free' && !outline.length;
    insert.disabled = save.disabled = identify.disabled = empty || busy;
    status.textContent = empty ? local(['沿要截取的区域拖动鼠标', 'Trace the region to capture']) : '';
  };
  const actions = tools.map(tool => {
    const control = button(local(tool.label), () => {
      mode = tool.name;
      for (const item of actions) item.setAttribute('aria-pressed', String(item === control));
      text.hidden = mode !== 'text';
      if (mode === 'text') text.focus();
    }, tool.icon);
    control.setAttribute('aria-pressed', String(tool.name === mode));
    return control;
  });
  const undo = button(local(['撤销截图标注', 'Undo screenshot annotation']), () => { changes.pop(); clearText(); redraw() }, 'undo-2');
  ribbon.append(...actions, shape, undo, text);
  shape.addEventListener('change', () => {
    actions[0]!.click();
    outline = [];
    clearText();
    redraw();
  });

  const output = () => {
    const composed = element('canvas');
    composed.width = bitmap.width;
    composed.height = bitmap.height;
    const paint = composed.getContext('2d')!;
    paint.drawImage(bitmap, 0, 0);
    for (const operation of changes) paintMark(paint, operation);
    const result = element('canvas');
    result.width = crop.width;
    result.height = crop.height;
    const clipped = result.getContext('2d')!;
    clipped.translate(-crop.x, -crop.y);
    clipped.clip(boundary(crop, outline), 'evenodd');
    clipped.drawImage(composed, 0, 0);
    return new Promise<Blob>((resolve, reject) => result.toBlob(blob => blob ? resolve(blob) : reject(new Error('PNG capture failed')), 'image/png'));
  };
  const footer = element('footer', 'office-capture-actions');
  let busy = false;
  const lock = (value: boolean) => {
    busy = value;
    ribbon.inert = frame.inert = footer.inert = ocr.readOnly = value;
    identify.disabled = save.disabled = insert.disabled = value;
  };
  const copy = button(local(['复制结果', 'Copy result']), () => app.act(() => navigator.clipboard.writeText(ocr.value)));
  const asText = button(local(options.word ? ['插入可编辑文字','Insert editable text'] : ['插入为文本框', 'Insert as text box']), () => app.act(async () => {
    if (busy || signal.aborted || !ocr.value.trim()) return;
    lock(true);
    try { await options.insertText(ocr.value); inserted=true; close() } finally { lock(false) }
  }));
  const updateText = () => {
    copy.hidden = asText.hidden = ocr.hidden;
    copy.disabled = asText.disabled = !ocr.value.trim();
  };
  function clearText() {
    // A transcribed crop is no longer valid after a change in pixels or mask.
    ocr.hidden=true; ocr.value=''; updateText();
  }
  ocr.addEventListener('input', updateText);
  updateText();
  const identify = button(local(['识别截图文字', 'Recognize screenshot text']), () => app.act(async () => {
    lock(true);
    try {
      const png = await output();
      if (signal.aborted) return;
      const value = await options.recognize(png, signal);
      if (signal.aborted) return;
      ocr.value = value;
      ocr.hidden = false;
      updateText();
      ocr.focus();
      status.textContent = ocr.value ? '' : local(['没有识别到文字', 'No text detected']);
    } finally { lock(false) }
  }));
  const save = button(local(['保存独立截图', 'Save screenshot image']), () => app.act(async () => {
    const png = await output();
    if (!signal.aborted) options.save(png);
  }));
  const insert = button(local(options.word ? ['插入当前文稿','Insert into document'] : ['插入当前页', 'Insert onto current slide']), () => app.act(async () => {
    lock(true);
    try {
      const selected = { x: crop.x / bitmap.width, y: crop.y / bitmap.height, width: crop.width / bitmap.width, height: crop.height / bitmap.height };
      const png = await output();
      if (signal.aborted) return;
      await options.insert(png, selected);
      inserted=true;
      close();
    } finally { lock(false) }
  }));
  footer.append(identify, copy, asText, save, insert);

  const locate = (event: PointerEvent): Point => {
    const bounds = rendered.getBoundingClientRect();
    return { x: Math.round(Math.max(0, Math.min(bitmap.width - 1, (event.clientX - bounds.left) / bounds.width * bitmap.width))),
      y: Math.round(Math.max(0, Math.min(bitmap.height - 1, (event.clientY - bounds.top) / bounds.height * bitmap.height))) };
  };
  rendered.addEventListener('pointerdown', event => {
    if (event.button !== 0) return;
    const a = locate(event);
    if (mode === 'text') {
      if (text.value.trim()) { clearText(); changes.push({ kind: 'text', point: a, text: text.value.trim() }); redraw() }
      return;
    }
    const kind = mode;
    const points = [a];
    rendered.setPointerCapture(event.pointerId);
    const drag = new AbortController();
    const listener = { signal: AbortSignal.any([signal, drag.signal]) };
    const update = (pointer: PointerEvent) => {
      if (pointer.pointerId !== event.pointerId) return;
      const b = locate(pointer);
      if (kind === 'crop' && shape.value === 'free') {
        const last = points[points.length - 1]!;
        if (points.length < 4000 && (last.x !== b.x || last.y !== b.y)) points.push(b);
        activeOutline = points;
        const xs = points.map(p => p.x);
        const ys = points.map(p => p.y);
        selection = area({ x: Math.min(...xs), y: Math.min(...ys) }, { x: Math.max(...xs), y: Math.max(...ys) });
      } else if (kind === 'crop') selection = area(a, b);
      else if (kind === 'pen') {
        if (points.length < 4000) points.push(b);
        preview = { kind, points };
      } else preview = { kind, a, b };
      redraw();
    };
    const finish = (pointer: PointerEvent) => {
      if (pointer.pointerId !== event.pointerId) return;
      let scan=false;
      if (pointer.type === 'pointerup') {
        update(pointer);
        if (selection && selection.width > 3 && selection.height > 3 && (!activeOutline ||
          points.length >= 3 && points.some(p => Math.abs((p.x - a.x) * (points[1]!.y - a.y) - (p.y - a.y) * (points[1]!.x - a.x)) > 1))) {
          clearText();
          scan=options.word?.readText===true;
          crop = selection;
          outline = activeOutline ?? [];
        }
        if (preview && Math.hypot(locate(pointer).x - a.x, locate(pointer).y - a.y) > 2) { clearText(); changes.push(preview) }
      }
      activeOutline = undefined;
      preview = undefined;
      selection = undefined;
      drag.abort();
      redraw();
      if(scan)identify.click();
    };
    rendered.addEventListener('pointermove', update, listener);
    rendered.addEventListener('pointerup', finish, listener);
    rendered.addEventListener('pointercancel', finish, listener);
  }, { signal });
  dialog.addEventListener('close', () => {
    controller.abort(); bitmap.close(); dialog.remove();
    if(!inserted&&!options.signal.aborted)options.word?.cancel();
  }, { once: true });
  options.signal.addEventListener('abort', close, { signal });
  dialog.append(header, ribbon, frame, ocr, status, footer);
  document.body.append(dialog);
  dialog.showModal();
  redraw();
}

function area(a: Point, b: Point): CaptureRect {
  return { x: Math.min(a.x, b.x), y: Math.min(a.y, b.y), width: Math.abs(a.x - b.x), height: Math.abs(a.y - b.y) };
}

function paintMark(surface: CanvasRenderingContext2D, operation: Mark): void {
  surface.save();
  surface.strokeStyle = surface.fillStyle = drawingColor;
  surface.lineWidth = Math.max(3, surface.canvas.width / 370);
  surface.lineCap = surface.lineJoin = 'round';
  if (operation.kind === 'text') {
    surface.font = `600 ${Math.max(19, Math.round(surface.canvas.width / 56))}px system-ui, sans-serif`;
    surface.textBaseline = 'top';
    surface.fillText(operation.text, operation.point.x, operation.point.y);
  } else if (operation.kind === 'pen') {
    surface.beginPath();
    surface.moveTo(operation.points[0]!.x, operation.points[0]!.y);
    for (const point of operation.points.slice(1)) surface.lineTo(point.x, point.y);
    surface.stroke();
  } else {
    const { a, b } = operation;
    const box = area(a, b);
    if (operation.kind === 'rectangle') surface.strokeRect(box.x, box.y, box.width, box.height);
    if (operation.kind === 'arrow') {
      const angle = Math.atan2(b.y - a.y, b.x - a.x), length = Math.min(20, Math.hypot(b.x - a.x, b.y - a.y) / 2);
      surface.beginPath();
      surface.moveTo(a.x, a.y);
      surface.lineTo(b.x, b.y);
      surface.lineTo(b.x - length * Math.cos(angle + .5), b.y - length * Math.sin(angle + .5));
      surface.moveTo(b.x, b.y);
      surface.lineTo(b.x - length * Math.cos(angle - .5), b.y - length * Math.sin(angle - .5));
      surface.stroke();
    }
    if (operation.kind === 'pixelate' && box.width && box.height) {
      const patch = element('canvas');
      patch.width = Math.max(1, Math.ceil(box.width / 14));
      patch.height = Math.max(1, Math.ceil(box.height / 14));
      patch.getContext('2d')!.drawImage(surface.canvas, box.x, box.y, box.width, box.height, 0, 0, patch.width, patch.height);
      surface.imageSmoothingEnabled = false;
      surface.clearRect(box.x, box.y, box.width, box.height);
      surface.drawImage(patch, 0, 0, patch.width, patch.height, box.x, box.y, box.width, box.height);
    }
  }
  surface.restore();
}

export function showSlideOcr(app: Workbench, recognized: string, signal: AbortSignal,
  insert?: (value: string) => Promise<void>): void {
  if (signal.aborted) return;
  const title = officeLabel(app, ['图片识别文字', 'Recognized image text']);
  const dialog = element('dialog', 'office-slide-ocr');
  dialog.setAttribute('aria-label', title);
  const area = element('textarea');
  area.value = recognized;
  area.rows = 9;
  area.placeholder = officeLabel(app, ['没有识别到文字', 'No text detected']);
  const close = () => dialog.close();
  dialog.append(field(title, area), button(officeLabel(app, ['复制结果', 'Copy result']), () => app.act(() => navigator.clipboard.writeText(area.value))));
  if (insert) {
    const submit = button(officeLabel(app, ['插入为文本框', 'Insert as text box']), () => app.act(async () => {
      if (!area.value.trim() || signal.aborted || !dialog.open) return;
      area.readOnly = submit.disabled = true;
      try {
        await insert(area.value);
        close();
      } finally { area.readOnly = submit.disabled = false; }
    }));
    submit.disabled = !area.value.trim();
    area.addEventListener('input', () => { submit.disabled = !area.value.trim(); });
    dialog.append(submit);
  }
  dialog.append(button(app.tr('close'), close));
  dialog.addEventListener('close', () => {
    signal.removeEventListener('abort', close);
    dialog.remove();
  }, { once: true });
  signal.addEventListener('abort', close, { once: true });
  document.body.append(dialog);
  dialog.showModal();
}
