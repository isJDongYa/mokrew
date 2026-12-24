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
import { setFieldsHidden } from './pptx-field-visibility.js';
import { itemAt } from '@mokrew/contracts/field-values';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import { pictureScope, type LocatedPicture } from './pptx-picture-scope.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export const pictureModes = {
  turn: ['旋转与翻转图片', 'Rotate or flip pictures'],
  crop: ['按尺寸裁剪图片', 'Crop pictures to size'],
  sharpen: ['锐化', 'Sharpen'],
  deskew: ['自动矫正', 'Automatic deskew'],
  background: ['移除或替换背景', 'Remove or replace background'],
  resize: ['修改图片尺寸', 'Resize pictures'],
  text: ['给图片加文字', 'Add picture text'],
  watermark: ['文字和图片水印', 'Text and picture watermarks'],
} as const;
export type AdjustmentMode = keyof typeof pictureModes;
type StampImage = { mime: string; dataBase64: string };
export type PictureAdjustment =
  | { mode: 'turn'; turn: 'right' | 'left' | 'horizontal' | 'vertical' }
  | { mode: 'crop'; ratio: boolean; width: number; height: number; x: number; y: number; radius: number }
  | { mode: 'sharpen'; amount: number }
  | { mode: 'deskew'; automatic: true }
  | { mode: 'deskew'; degrees: number }
  | { mode: 'resize'; percent: number }
  | { mode: 'resize'; width: number; height: number; lock: boolean }
  | { mode: 'background'; tolerance: number; color?: string; image?: StampImage }
  | ({ mode: 'stamp'; size: number; angle: number; opacity: number; x: number; y: number; tile: boolean; gap: number }
      & ({ image: StampImage } | { text: string; color: string; font: string }));
type Result = { base64: string; correction?: number };
type Callbacks = {
  preview: (picture: LocatedPicture, adjustment: PictureAdjustment) => Promise<Result>;
  apply: (pictures: LocatedPicture[], adjustment: PictureAdjustment) => Promise<void>;
  download: (pictures: LocatedPicture[], adjustment: PictureAdjustment) => Promise<void>;
};

export function openPictureAdjustment(app: Workbench, mode: AdjustmentMode, slides: Fields[], slideId: string, selected: Fields[],
  signal: AbortSignal, actions: Callbacks) {
  const t = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const dialog = element('dialog', 'office-picture-background pptx-picture-adjustment');
  const title = officeLabel(app, pictureModes[mode]);
  dialog.setAttribute('aria-label', title);
  const finish = () => dialog.close();
  const header = element('header');
  header.append(element('strong', '', title), button(app.tr('close'), finish, 'x'));
  const body = element('div', 'pptx-adjustment-body');
  const settings = element('div', 'pptx-adjustment-fields');
  const viewport = element('div', 'office-picture-background-canvas');
  const photo = element('img');
  const status = element('span');
  status.setAttribute('role', 'status');
  const number = (name: string, value: number, min: number, max: number) => {
    const control = input(name, String(value), 'number');
    control.min = String(min); control.max = String(max); control.step = 'any'; control.required = true;
    settings.append(field(name, control));
    return control;
  };
  const select = (name: string, values: string[], initial = 0) => {
    const control = element('select');
    control.setAttribute('aria-label', name);
    values.forEach((value, i) => control.add(new Option(value, String(i))));
    control.selectedIndex = initial;
    settings.append(field(name, control));
    return control;
  };
  const check = (name: string, checked = false) => {
    const control = input(name, '', 'checkbox');
    control.checked = checked;
    const wrapper = element('label');
    wrapper.append(control, name);
    settings.append(wrapper);
    return control;
  };
  function show(control: HTMLElement, visible: boolean) {
    setFieldsHidden(!visible, control);
  }
  const range = pictureScope(app,settings,slides,slideId,selected,mode === 'turn' ? 'turn' : 'edit');
  const page = select(t('预览图片', 'Preview picture'), []);
  function repopulate() {
    const pictures = range.pictures();
    page.replaceChildren(...pictures.map((picture, i) => new Option(
      (i+1)+' / '+pictures.length+'  '+t('第 '+picture.sourcePage+' 页','Slide '+picture.sourcePage)+' · '+(picture.name || picture.id),String(i))));
  }
  repopulate();
  range.select.oninput = repopulate;
  function overlayFile() {
    const name = t('本地图片', 'Local picture');
    const control = input(name, '', 'file');
    control.accept = 'image/png,image/jpeg';
    settings.append(field(name, control));
    return { control, read: async () => {
      const file = control.files?.[0];
      if (!file || file.size > 12*1024*1024 || !['image/jpeg', 'image/png'].includes(file.type)) {
        throw new Error(t('请选择不超过 12 MB 的 PNG 或 JPEG', 'Select a PNG or JPEG up to 12 MB'));
      }
      const url = await new Promise<string>((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(String(reader.result));
        reader.onerror = () => reject(reader.error);
        reader.readAsDataURL(file);
      });
      return { mime: file.type, dataBase64: itemAt(url.split(','), 1) };
    } };
  }
  function controls(): () => Promise<PictureAdjustment> {
    if (mode === 'sharpen') {
      const amount = number(t('锐化强度 (%)', 'Sharpness (%)'), 80, 1, 200);
      return async () => ({ mode, amount: amount.valueAsNumber });
    }
    if (mode === 'deskew') {
      const auto = check(t('逐张自动判断', 'Estimate each picture separately'), true);
      const angle = number(t('手动角度 (°)', 'Manual angle (°)'), 1, -20, 20);
      return async () => {
        show(angle, !auto.checked);
        return auto.checked ? { mode, automatic: true } : { mode, degrees: angle.valueAsNumber };
      };
    }
    if (mode === 'turn') {
      const turn = select(t('旋转与翻转', 'Rotation or reflection'), [t('向右旋转 90°', 'Rotate right 90°'),
        t('向左旋转 90°', 'Rotate left 90°'), t('水平翻转', 'Flip horizontally'), t('垂直翻转', 'Flip vertically')]);
      return async () => ({ mode, turn: itemAt(['right', 'left', 'horizontal', 'vertical'] as const, turn.selectedIndex) });
    }
    if (mode === 'crop') {
      const type = select(t('裁剪方式', 'Crop mode'), [t('固定大小（px）', 'Fixed size (px)'), t('固定比例', 'Fixed aspect ratio')]);
      const width = number(t('裁剪宽度', 'Crop width'), 460, 1, 4096);
      const height = number(t('裁剪高度', 'Crop height'), 249, 1, 4096);
      const swap = button(t('交换宽高', 'Swap width and height'), () => {
        [width.value, height.value] = [height.value, width.value];
        width.dispatchEvent(new Event('input', { bubbles: true }));
      });
      settings.append(swap);
      const x = number(t('水平位置 (%)', 'Horizontal position (%)'), 50, 0, 100);
      const y = number(t('垂直位置 (%)', 'Vertical position (%)'), 50, 0, 100);
      const radius = number(t('圆角半径（px）', 'Corner radius (px)'), 0, 0, 2048);
      return async () => ({ mode, ratio: type.selectedIndex === 1, width: width.valueAsNumber, height: height.valueAsNumber,
        x: x.valueAsNumber, y: y.valueAsNumber, radius: radius.valueAsNumber });
    }
    if (mode === 'resize') {
      const method = select(t('尺寸模式', 'Resize mode'), [t('等比缩放', 'Scale'), t('指定尺寸', 'Dimensions')]);
      const percent = number(t('缩放比例 (%)', 'Scale (%)'), 100, 1, 1000);
      const unit = select(t('单位', 'Unit'), ['px', 'cm', 'mm', 'in']);
      const width = number(t('宽度', 'Width'), 1280, 0.01, 4096);
      const height = number(t('高度', 'Height'), 720, 0.01, 4096);
      const swap = button(t('交换宽高', 'Swap width and height'), () => {
        [width.value, height.value] = [height.value, width.value];
        width.dispatchEvent(new Event('input', { bubbles: true }));
      });
      settings.append(swap);
      const lock = check(t('等比适应指定范围', 'Fit within these dimensions'), true);
      settings.append(element('small', '', t('按 96 像素/英寸换算，最长边 4096 像素。', '96 px/in. Up to 4096 px per side.')));
      const ratio = () => [1, 96 / 2.54, 96 / 25.4, 96][unit.selectedIndex] ?? 1;
      let previous = ratio();
      unit.addEventListener('input', () => {
        for (const size of [width, height]) size.value = String(Number((size.valueAsNumber * previous / ratio()).toFixed(4)));
        previous = ratio();
      });
      return async () => {
        const relative = method.value === '0';
        show(percent, relative);
        for (const control of [unit, width, height, lock]) show(control, !relative);
        swap.hidden = relative;
        if (relative) {
          if (!percent.validity.valid) throw new Error(t('缩放比例范围为 1% 至 1000%', 'Scale must be 1–1000%'));
          return { mode, percent: percent.valueAsNumber };
        }
        const w = Math.round(width.valueAsNumber * ratio()), h = Math.round(height.valueAsNumber * ratio());
        if (!Number.isFinite(w + h) || w < 1 || w > 4096 || h < 1 || h > 4096) {
          throw new Error(t('宽高换算后应为 1 至 4096 像素', 'Each dimension must be 1–4096 pixels'));
        }
        return { mode, width: w, height: h, lock: lock.checked };
      };
    }
    if (mode === 'background') {
      const tolerance = number(t('背景色容差', 'Tolerance'), 22, 1, 100);
      const kind = select(t('背景填充', 'Background fill'), [t('透明', 'Transparent'), t('纯色', 'Solid'), t('图片', 'Picture')]);
      const color = input(t('背景颜色', 'Background color'), '#ffffff', 'color');
      settings.append(field(color.placeholder, color));
      const file = overlayFile();
      return async () => {
        show(color, kind.value === '1'); show(file.control, kind.value === '2');
        return { mode, tolerance: tolerance.valueAsNumber,
          ...(kind.value === '1' ? { color: color.value } : kind.value === '2' ? { image: await file.read() } : {}) };
      };
    }
    const watermark = mode === 'watermark';
    const kind = watermark ? select(t('水印类型', 'Watermark type'), [t('文字', 'Text'), t('图片', 'Picture')]) : undefined;
    const file = watermark ? overlayFile() : undefined;
    const text = input(t('文字内容', 'Text'), watermark ? t('样稿', 'Draft') : '');
    text.maxLength = 160;
    const font = input(t('字体', 'Font'), 'Arial');
    const color = input(t('字色', 'Text colour'), '#ffffff', 'color');
    for (const c of [text, font, color]) settings.append(field(c.placeholder, c));
    const size = number(t('字号或图高（短边 %）', 'Size (% of short side)'), 10, 1, 100);
    const opacity = number(t('不透明度 (%)', 'Opacity (%)'), watermark ? 65 : 100, 1, 100);
    const angle = number(t('角度 (°)', 'Angle (°)'), watermark ? -30 : 0, -360, 360);
    const position = select(t('位置', 'Position'), [
      t('左上', 'Top left'), t('上中', 'Top centre'), t('右上', 'Top right'),
      t('左中', 'Left'), t('居中', 'Centre'), t('右中', 'Right'),
      t('左下', 'Bottom left'), t('下中', 'Bottom centre'), t('右下', 'Bottom right'), t('自定义', 'Custom'),
    ], 4);
    const x = number(t('水平位置 (%)', 'Horizontal position (%)'), 50, 0, 100);
    const y = number(t('垂直位置 (%)', 'Vertical position (%)'), 50, 0, 100);
    const tile = watermark ? check(t('平铺', 'Tile')) : undefined;
    const gap = number(t('间距（短边 %）', 'Gap (% of short side)'), 12, 0, 200);
    return async () => {
      const picture = kind?.value === '1';
      for (const c of [text, font, color]) show(c, !picture);
      if (file) show(file.control, picture);
      const index = position.selectedIndex;
      show(x, index === 9); show(y, index === 9); show(gap, Boolean(tile?.checked));
      if (!picture && !text.value.trim()) throw new Error(t('请输入文字', 'Enter text'));
      return { mode: 'stamp', size: size.valueAsNumber, angle: angle.valueAsNumber, opacity: opacity.valueAsNumber,
        x: index === 9 ? x.valueAsNumber : index % 3 * 50, y: index === 9 ? y.valueAsNumber : Math.floor(index / 3) * 50,
        tile: !!tile?.checked, gap: gap.valueAsNumber, ...(picture && file ? { image: await file.read() }
          : { text: text.value, color: color.value, font: font.value }) };
    };
  }
  const read = controls();
  let generation = 0, timer = 0;
  let current: PictureAdjustment | undefined;
  const disable = (value: boolean) => { apply.disabled = download.disabled = value };
  const commit = async (write: boolean) => {
    if (!current || signal.aborted) return;
    disable(true);
    settings.inert = true;
    try {
      if (write) { await actions.apply(range.pictures(), current); finish() }
      else await actions.download(range.pictures(), current);
    } finally { settings.inert = false; disable(!current) }
  };
  const apply = textButton(t('应用到所选图片', 'Apply to selected pictures'), () => app.act(() => commit(true)), 'check');
  const download = textButton(t('导出副本', 'Export copies'), () => app.act(() => commit(false)), 'download');
  const footer = element('footer');
  footer.append(status, download, apply);
  viewport.append(photo);
  body.append(viewport, settings);
  dialog.append(header, body, footer);
  // Start the initial preview and isolated edits promptly. During a burst
  // coalesce intermediate input and let only its last value enable Apply.
  let lastInput = -Infinity;
  const refresh = (event?: Event) => {
    const now = performance.now();
    const delay = event && (!current || now - lastInput < 150) ? 150 : 0;
    if (event) lastInput = now;
    const next = ++generation;
    clearTimeout(timer);
    current = undefined;
    disable(true);
    status.textContent = t('正在预览…', 'Previewing…');
    timer = window.setTimeout(async () => {
      try {
        const adjustment = await read();
        if (next !== generation) return;
        const selected = range.pictures()[page.selectedIndex];
        if (!selected) return;
        const result = await actions.preview(selected,adjustment);
        if (next !== generation) return;
        const url = 'data:image/png;base64,' + result.base64;
        photo.alt = itemAt(page.selectedOptions, 0).text;
        photo.src = url;
        await photo.decode();
        if (next !== generation) return;
        current = adjustment;
        status.textContent = photo.naturalWidth + ' × ' + photo.naturalHeight + ' px'
          + (result.correction === undefined ? '' : '   ' + result.correction + '°');
        disable(false);
      } catch (error) {
        if (next !== generation) return;
        photo.removeAttribute('src');
        status.textContent = error instanceof Error ? error.message : String(error);
      }
    }, delay);
  };
  settings.addEventListener('input', refresh);
  signal.addEventListener('abort', finish, { once: true });
  dialog.addEventListener('close', () => {
    generation++;
    clearTimeout(timer);
    signal.removeEventListener('abort', finish);
    dialog.remove();
  }, { once: true });
  document.body.append(dialog);
  dialog.showModal();
  refresh();
}
