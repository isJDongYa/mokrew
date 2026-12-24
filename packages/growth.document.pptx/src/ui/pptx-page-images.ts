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
import { stampPicture } from '@mokrew/pptx-shared/pptx-picture-effects';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import { officeArchive } from '@mokrew/document/ui/office-print';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { pictureSurface } from '@mokrew/workbench/ui/picture';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export function imagePageOrder(range: string, count: number): number[] {
  const pages = new Set<number>();
  for (const token of range.split(/[,，、]/u)) {
    const match = /^\s*(\d+)\s*(?:[-–]\s*(\d+))?\s*$/u.exec(token);
    if (!match) return [];
    const first = Number(match[1]), last = Number(match[2] ?? match[1]);
    if (Math.min(first, last) < 1 || Math.max(first, last) > count) return [];
    const step = first > last ? -1 : 1;
    for (let i = first; i !== last + step; i += step) pages.add(i);
  }
  return [...pages];
}

function encode(canvas: HTMLCanvasElement, mime: string): Promise<Blob> {
  return new Promise((resolve, reject) => canvas.toBlob(
    file => file && file.type === mime ? resolve(file) : reject(new Error('Could not encode slide image')), mime, .95));
}

type Options = {
  name: string; count: number; current: number; signal: AbortSignal;
  render: (page: number, density: number, transparent: boolean) => Promise<Blob>;
  download: (file: Blob, name: string) => Promise<void>;
};

export function openPageImages(app: Workbench, options: Options): void {
  const { name, count, current, signal } = options;
  const local = (zh: string, en: string) => officeLabel(app, [zh,en]);
  const dialog = element('dialog', 'office-picture-background pptx-picture-adjustment');
  const title = local('导出幻灯片图片', 'Export slide images');
  dialog.setAttribute('aria-label', title);
  const close = () => dialog.close();
  const header = element('header');
  header.append(element('strong', '', title + ' · ' + name), button(app.tr('close'), close, 'x'));
  const body = element('div', 'pptx-adjustment-body');
  const viewport = element('div', 'pptx-page-image-preview');
  const settings = element('div', 'pptx-adjustment-fields');
  const select = (label: string, choices: string[]) => {
    const box = element('select');
    choices.forEach((text, i) => box.add(new Option(text, String(i))));
    box.setAttribute('aria-label', label);
    settings.append(field(label, box));
    return box;
  };
  const entry = (label: string, value: string, type = 'text') => {
    const control = input(label, value, type);
    settings.append(field(label, control));
    return control;
  };
  const output = select(local('导出方式', 'Output'), [local('当前页', 'Current slide'),
    local('逐页图片', 'Separate images'), local('合成长图', 'Vertical strip')]);
  const range = entry(local('页码', 'Page range'), '1-' + count);
  const hint = element('small', '', local('例如 3, 5-2。重复页只保留首次。', 'E.g. 3, 5-2. Duplicate pages are skipped.'));
  settings.append(hint);
  const format = select(local('格式', 'Format'), ['PNG', 'JPEG']);
  const scales = [1, 2, 3, 6];
  const density = select(local('渲染倍率', 'Render scale'), scales.map(scale => scale + '×'));
  const transparent = entry(local('透明页底', 'Transparent page background'), '', 'checkbox');
  const margin = entry(local('边距 (px)', 'Margin (px)'), '0', 'number');
  const gap = entry(local('页间距 (px)', 'Page spacing (px)'), '12', 'number');
  const background = entry(local('画布底色', 'Canvas colour'), '#ffffff', 'color');
  const watermark = entry(local('水印（可留空）', 'Watermark (optional)'), '');
  watermark.maxLength = 100;
  const color = entry(local('水印颜色', 'Watermark colour'), '#4b5563', 'color');
  const alpha = entry(local('不透明度 (%)', 'Opacity (%)'), '45', 'number');
  const position = select(local('水印位置', 'Watermark position'), [
    local('右下', 'Bottom right'), local('居中', 'Centre'), local('左上', 'Top left'),
  ]);
  const status = element('span');
  status.setAttribute('role', 'status');
  let version = 0, timer = 0, ready: { file: Blob; filename: string } | undefined;
  const urls: string[] = [];
  const clear = () => {
    viewport.replaceChildren();
    urls.splice(0).forEach(url => URL.revokeObjectURL(url));
    ready = undefined;
    save.disabled = true;
  };
  const show = (blob: Blob, alt: string) => {
    const image = element('img');
    image.alt = alt;
    image.src = URL.createObjectURL(blob);
    urls.push(image.src);
    viewport.append(image);
  };
  const save = textButton(local('导出图片', 'Export images'), () => app.act(async () => {
    if (!ready) return;
    save.disabled = true;
    try { await options.download(ready.file, ready.filename); close() }
    finally { save.disabled = !ready }
  }), 'download');
  const footer = element('footer');
  footer.append(status, textButton(local('取消', 'Cancel'), close, 'x'), save);
  body.append(viewport, settings);
  dialog.append(header, body, footer);
  async function build(token: number) {
    const pages = output.value === '0' ? [current] : imagePageOrder(range.value, count);
    if (!pages.length) throw new Error(local('请输入有效页码', 'Enter a valid page range'));
    const long = output.value === '2';
    const pad = long ? margin.valueAsNumber : 0;
    const space = long ? gap.valueAsNumber : 0;
    if (![pad, space].every(x => Number.isInteger(x) && x >= 0 && x <= 2048)) {
      throw new Error(local('边距和间距须在 0 到 2048 像素之间', 'Use 0 to 2048 pixels for spacing and margins'));
    }
    const mark = watermark.value.trim();
    const opacity = alpha.valueAsNumber;
    if (mark && !(opacity > 0 && opacity <= 100)) throw new Error(local('请输入有效的不透明度', 'Enter a valid opacity'));
    const mime = format.value === '1' ? 'image/jpeg' : 'image/png';
    const ext = mime === 'image/jpeg' ? '.jpg' : '.png';
    const scale = scales[density.selectedIndex] ?? 1;
    const clearBackground = transparent.checked && mime === 'image/png';
    const where = [97, 50, 3][position.selectedIndex] ?? 50;
    let strip: CanvasRenderingContext2D | undefined;
    const files: Record<string, Uint8Array> = {};
    const base = name.slice(0, 96);
    let pixels = '', budget = 192 * 1024 * 1024;
    for (const [index, page] of pages.entries()) {
      status.textContent = (index + 1) + ' / ' + pages.length;
      const blob = await options.render(page, scale, clearBackground);
      if (token !== version) return;
      const bitmap = await createImageBitmap(blob);
      const { width, height } = bitmap;
      const total = 2 * pad + pages.length * height + (pages.length - 1) * space;
      const y = long ? pad + index * (height + space) : 0;
      let ctx: CanvasRenderingContext2D;
      try {
        if (token !== version) return;
        if (long && (total > 32767 || (width + 2*pad) * total > 48_000_000)) {
          throw new RangeError(local('长图过大，请减少页数或降低倍率', 'Reduce the page count or scale for a shorter image'));
        }
        ctx = strip ?? pictureSurface(width + pad*2, long ? total : height);
        if (ctx.canvas.width !== width + 2*pad || long && ctx.canvas.height !== total) {
          throw new Error(local('长图要求相同页面尺寸', 'Use slides of the same size'));
        }
        if (!strip && !clearBackground && (long || mime === 'image/jpeg')) {
          ctx.fillStyle = background.value;
          ctx.fillRect(0, 0, ctx.canvas.width, ctx.canvas.height);
        }
        ctx.drawImage(bitmap, pad, y);
        if (mark) {
          ctx.save();
          ctx.translate(pad, y);
          stampPicture<ImageBitmap>(ctx, width, height, { x: where, y: where, opacity, text: mark, font: 'Arial',
            color: color.value, tile: false, angle: 0, size: 5, gap: 0 });
          ctx.restore();
        }
      } finally { bitmap.close() }
      pixels = ctx.canvas.width + ' × ' + ctx.canvas.height + ' px';
      if (long) {
        strip = ctx;
        if (index !== pages.length - 1) continue;
      }
      const file = await encode(ctx.canvas, mime);
      if (token !== version) return;
      budget -= file.size;
      if (budget < 0) throw new Error(local('输出过大，请减少页数', 'Reduce the number of slides'));
      const filename = base + (long ? '-strip' : '-' + String(index + 1).padStart(3, '0') + '-p' + page) + ext;
      show(file, filename);
      if (long || pages.length === 1) ready = { file, filename };
      else files[filename] = new Uint8Array(await file.arrayBuffer());
      if (token !== version) return;
    }
    if (!ready) ready = { file: new Blob([new Uint8Array(officeArchive(files))], { type: 'application/zip' }), filename: base + '-pages.zip' };
    status.textContent = pages.length + local(' 页 · ', ' slides · ') + pixels;
    save.disabled = false;
  }
  const refresh = () => {
    clear();
    const token = ++version;
    clearTimeout(timer);
    hint.hidden = output.value === '0';
    setFieldsHidden(hint.hidden, range);
    setFieldsHidden(output.value !== '2', gap, margin);
    setFieldsHidden(format.value !== '0', transparent);
    setFieldsHidden(format.value === '0' && (output.value !== '2' || transparent.checked), background);
    setFieldsHidden(!watermark.value.trim(), color, position, alpha);
    status.textContent = local('生成预览…', 'Rendering…');
    timer = window.setTimeout(() => build(token).catch((error: unknown) => {
      if (token !== version) return;
      clear();
      status.textContent = error instanceof Error ? error.message : String(error);
    }), 240);
  };
  settings.addEventListener('input', refresh);
  signal.addEventListener('abort', close, { once: true });
  dialog.addEventListener('close', () => {
    version++; clearTimeout(timer); clear(); dialog.remove();
    signal.removeEventListener('abort', close);
  }, { once: true });
  document.body.append(dialog);
  dialog.showModal();
  refresh();
}
