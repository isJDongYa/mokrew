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
import type { SlideCommand } from './slide-command.js';
import { pictureExportNames } from '@mokrew/document/drawing/picture-export';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { decodeBase64, officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { itemAt, numeric, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { pictureBitmap, pictureSurface } from '@mokrew/workbench/ui/picture';
import { slideTargets } from './slide-canvas-controls.js';
import { slidePictureResources } from './slide-picture-sources.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Asset = { mime: string; base64: string };
type Original = { hash: string; url: string; bytes: number; width: number; height: number };
type Result = { url: string; width: number; height: number; bytes: number; erase: boolean };
type Entry = {
  page: number; slideId: string; shape: Fields; resource: string; name: string; size: number;
  selected: boolean; reason: string; failed?: boolean; original?: Original; result?: Result;
  row: HTMLElement; toggle: HTMLInputElement; detail: HTMLElement; pending: boolean;
};

const kb = (bytes: number) => (bytes / 1024).toFixed(2) + ' KB';
const describe = (item: Original | Result) => item.width + ' × ' + item.height + ' · ' + kb(item.bytes);

function encode(bitmap: ImageBitmap, shape: Fields, dpi: number, longest: number, quality: number, erase: boolean, mime: string) {
  const crop = object(shape.crop);
  const box = object(shape.bounds);
  const margins = ['left', 'right', 'top', 'bottom'].map(key => numeric(crop[key]) / 100);
  const [left = 0, right = 0, top = 0, bottom = 0] = margins;
  const visibleWidth = 1 - left - right, visibleHeight = 1 - top - bottom;
  erase = erase && margins.some(side => side !== 0);
  if (erase && margins.some(side => side < 0)) throw new RangeError('Cannot discard negative crop margins');
  const x = erase ? Math.round(bitmap.width * left) : 0, y = erase ? Math.round(bitmap.height * top) : 0;
  const w = erase ? Math.round(bitmap.width * visibleWidth) : bitmap.width;
  const h = erase ? Math.round(bitmap.height * visibleHeight) : bitmap.height;
  if (!w || !h || visibleWidth <= 0 || visibleHeight <= 0) throw new RangeError('Empty crop');
  const scale = Math.min(1, dpi ? Math.max(
    numeric(box.width) * dpi / (914400 * bitmap.width * visibleWidth),
    numeric(box.height) * dpi / (914400 * bitmap.height * visibleHeight),
  ) : longest / Math.max(w, h));
  const width = Math.max(1, Math.round(w * scale)), height = Math.max(1, Math.round(h * scale));
  const ctx = pictureSurface(width, height);
  ctx.imageSmoothingQuality = 'high';
  ctx.drawImage(bitmap, x, y, w, h, 0, 0, width, height);
  const url = ctx.canvas.toDataURL(mime, quality / 100);
  const bytes = decodeBase64(url.slice(url.indexOf(',') + 1)).length;
  return { url, width, height, bytes, erase };
}

// Encode real candidates with the same encoder used for the final image. PNG
// size is not proportional to its pixel count, especially for flat artwork.
function encodeToLimit(bitmap: ImageBitmap, shape: Fields, limit: number, quality: number, erase: boolean, mime: string) {
  let low = 1, high = Math.max(bitmap.width, bitmap.height);
  let best: Result | undefined;
  while (low <= high) {
    const side = Math.floor((low + high) / 2);
    const result = encode(bitmap, shape, 0, side, quality, erase, mime);
    if (result.bytes <= limit) {
      best = result;
      low = side + 1;
    } else high = side - 1;
  }
  return best;
}

function shareBudget(selected: Entry[], total: number) {
  // Small originals that already fit stay unchanged. Divide the remaining
  // bytes between the other selected uses, even if they share a media part.
  const ordered = [...selected].sort((a,b) => a.size - b.size);
  const limits = new Map<Entry, number>();
  for (const [index, entry] of ordered.entries()) {
    const available = Math.floor(total / (ordered.length - index));
    const limit = entry.size ? Math.min(entry.size, available) : available;
    limits.set(entry,limit);
    total -= limit;
  }
  return limits;
}

export function openSlidePictureCompression(app: Workbench, slides: Fields[], slideId: string, ids: string[], signal: AbortSignal,
  load: (resource: string) => Promise<Asset>, save: (commands: SlideCommand[]) => Promise<void>,
  exportImages: (files: Record<string, Uint8Array>) => Promise<void>, bySize = false) {
  const label = (caption: Caption) => officeLabel(app, caption);
  const dialog = element('dialog', 'mcp-dialog slide-compress');
  const header = element('header');
  const title = element('h2', '', label(['图片压缩', 'Compress pictures']));
  dialog.setAttribute('aria-label', title.textContent);
  const counter = element('span');
  header.append(title, counter);
  const main = element('div', 'slide-compress-main');
  const rail = element('div', 'slide-compress-rail');
  const list = element('div', 'slide-compress-list');
  const filter = element('select');
  filter.setAttribute('aria-label', label(['按体积筛选', 'Filter by file size']));
  filter.append(new Option(label(['全部图片', 'All pictures']), '0'));
  for (const threshold of [4, 10, 100, 500, 1024]) filter.append(new Option('≥ ' + threshold + ' KB', String(threshold)));
  const box = element('div', 'slide-compress-settings');
  const preview = element('div', 'slide-compress-preview');
  const dpi = element('select');
  dpi.append(new Option(label(['150 dpi · 网页 / 屏幕', '150 dpi · Web / screen']), '150'),
    new Option('96 dpi', '96'), new Option('220 dpi', '220'), new Option('300 dpi', '300'), new Option('330 dpi', '330'),
    new Option(label(['指定最长边', 'Maximum dimension']), '0'));
  dpi.setAttribute('aria-label', label(['分辨率','Resolution']));
  const mode = element('select');
  mode.setAttribute('aria-label', label(['压缩方式','Compression mode']));
  mode.append(new Option(label(['指定分辨率','Resolution']), 'resolution'),
    new Option(label(['每张图片小于','Each picture under']), 'each'),
    new Option(label(['选中图片合计小于','Selection total under']), 'total'));
  const targetSize = input(label(['目标体积','Target size']), '100', 'number');
  targetSize.required = true;
  targetSize.min = '0.001';
  targetSize.max = '1048576';
  targetSize.step = 'any';
  const unit = element('select');
  unit.setAttribute('aria-label', label(['体积单位','Size unit']));
  unit.append(new Option('KB','1024'),new Option('MB','1048576'));
  const budget = () => Math.max(0,Math.ceil(targetSize.valueAsNumber * Number(unit.value))-1);
  const sizeField = field(targetSize.placeholder, targetSize);
  const unitField = field(unit.getAttribute('aria-label') ?? '',unit);
  sizeField.hidden = unitField.hidden = true;
  const length = input(label(['最长边（像素）', 'Maximum side (pixels)']), '1280', 'number');
  length.min = '64'; length.max = '4096'; length.required = true;
  const lengthField = field(length.placeholder, length);
  lengthField.hidden = true;
  const quality = input(label(['JPEG 品质 (%)', 'JPEG quality (%)']), '82', 'number');
  quality.min = '10'; quality.max = '100'; quality.required = true;
  const discard = input(label(['删除图片裁剪区域', 'Delete cropped areas']), '', 'checkbox');
  const warning = element('span', 'muted');
  const choices = element('div', 'slide-compress-choices');
  const footer = element('footer');
  const summary = element('output');
  const error = element('p', 'form-popover-error');
  error.setAttribute('role', 'alert');
  const apply = button(label(['压缩', 'Compress']), () => {
    if (mode.value === 'resolution') { void commit(); return }
    const count = entries.filter(entry => entry.toggle.checked && entry.result).length;
    message.textContent = label(['即将替换 ' + count + ' 处图片，未选位置不变。可以撤销。',
      'Replace ' + count + ' pictures? Unselected references will not change. You can undo this action.']);
    main.inert = footer.inert = true;
    replace.hidden = false;
    back.focus();
  }, undefined, 'primary-button');
  const cancel = button(label(['取消', 'Cancel']), () => exit(), undefined, 'flat-button');
  const replace = element('div', 'slide-compress-confirm');
  replace.hidden = true;
  const message = element('strong');
  const back = button(label(['返回预览', 'Back to preview']), () => {
    replace.hidden = true;
    main.inert = footer.inert = false;
    apply.focus();
  }, undefined, 'flat-button');
  replace.append(message, back, button(label(['确认替换','Replace pictures']), () => {
    back.click();
    void commit();
  }, undefined, 'primary-button'));
  const confirm = element('div', 'slide-compress-confirm');
  const keep = button(label(['继续编辑', 'Keep editing']), () => { confirm.hidden = true; main.inert = footer.inert = false; cancel.focus() }, undefined, 'primary-button');
  confirm.append(element('strong', '', label(['图片未保存', 'Unsaved picture changes'])),
    button(label(['放弃并退出', 'Discard and exit']), () => dialog.close(), undefined, 'flat-button'), keep);
  confirm.hidden = true;
  let changed = false, saving = false, generation = 0;
  const entries: Entry[] = [];
  let current: Entry | undefined;
  for (const [index, slide] of slides.entries()) {
    for (const { shape } of slideTargets(records(slide.elements))) {
      if (shape.type !== 'image') continue;
      const resource = slidePictureResources(shape).resource;
      const sources = object(shape.pictureSources);
      const source = object(sources.embedded);
      const locks = object(shape.locks);
      const reason = locks.noCrop || locks.noSelect ? label(['已锁定', 'Locked'])
        : !/\.(png|jpe?g)$/iu.test(resource) || sources.original || sources.link || sources.vector || sources.vectorLink
          ? label(['不支持此来源', 'Unsupported source']) : '';
      const name = label(['第 ' + (index + 1) + ' 页', 'Slide ' + (index + 1)]) + ' · ' + (stringValue(shape.name) || shape.id);
      const row = element('div', 'slide-compress-row');
      const toggle = input(name, '', 'checkbox');
      const detail = element('small', '', reason || kb(numeric(source.byteLength)));
      const selected = slide.id === slideId && ids.includes(stringValue(shape.id));
      const entry: Entry = { page: index + 1, slideId: stringValue(slide.id), shape, resource, name, selected, reason,
        size: numeric(source.byteLength), toggle, row, detail, pending: false };
      toggle.disabled = Boolean(reason);
      toggle.checked = selected && !reason;
      toggle.onchange = () => { changed = true; current = entry; render(); void calculate() };
      const focus = button(name, () => { current = entry; render(); void calculate() }, undefined, 'slide-compress-item');
      focus.append(detail);
      row.dataset.picture = String(slide.id) + ':' + String(shape.id);
      const retry = button(label(['重试', 'Retry']), () => {
        entry.reason = '';
        entry.failed = false;
        entry.toggle.disabled = false;
        entry.toggle.checked = true;
        current = entry;
        void calculate();
      }, 'refresh-cw');
      retry.hidden = true;
      row.append(toggle, focus, retry);
      list.append(row);
      entries.push(entry);
    }
  }
  current = entries.find(item => item.toggle.checked) ?? entries[0];
  const choose = (caption: Caption, accept: (item: Entry) => boolean) =>
    button(label(caption), () => {
      for (const entry of entries) entry.toggle.checked = !entry.reason && accept(entry);
      changed = true;
      current = entries.find(item => item.toggle.checked && !item.row.hidden) ?? current;
      render();
      void calculate();
    }, undefined, 'flat-button');
  choices.append(choose(['仅选中图片', 'Selection'], item => item.selected),
    choose(['本页', 'This slide'], item => item.slideId === slideId), choose(['全部', 'All'], () => true));
  const tools = element('div', 'slide-compress-choices');
  const tiles = button(label(['图块视图','Tile view']), () => {
    const active = list.classList.toggle('slide-compress-tiles');
    tiles.setAttribute('aria-pressed', String(active));
    render();
  }, 'layout-grid');
  const reset = button(label(['重置', 'Reset']), () => {
    mode.value = bySize ? 'each' : 'resolution';
    filter.value = '0';
    for (const entry of entries) {
      entry.toggle.checked = entry.selected && !entry.reason;
      entry.row.hidden = false;
    }
    current = entries.find(item => item.toggle.checked) ?? entries[0];
    targetSize.value = '100'; unit.value = '1024'; quality.value = '82'; dpi.value = '150';
    length.value = '1280'; discard.checked = false;
    mode.dispatchEvent(new Event('input'));
    changed = false;
  }, undefined, 'flat-button');
  const level = element('select');
  level.setAttribute('aria-label', label(['压缩程度', 'Compression level']));
  level.append(new Option(label(['自定义', 'Custom']), ''), new Option(label(['轻度 · 高品质', 'Light · High quality']), '88'),
    new Option(label(['中度 · 品质均衡', 'Medium · Balanced']), '65'), new Option(label(['强力 · 小体积', 'Strong · Smaller']), '40'));
  level.onchange = () => {
    if (!level.value) return;
    const value = level.value;
    quality.value = value;
    mode.value = 'resolution';
    dpi.value = value === '88' ? '220' : value === '65' ? '150' : '96';
    mode.dispatchEvent(new Event('input'));
    level.value = value;
  };
  tools.append(tiles, choose(['清空队列','Clear queue'], () => false), reset);
  rail.append(filter, list, choices, tools);
  const settings = element('div', 'slide-compress-inputs');
  settings.append(field(label(['分辨率', 'Resolution']), dpi), lengthField, field(quality.placeholder, quality));
  const budgetSettings = element('div', 'slide-compress-inputs');
  budgetSettings.append(field(mode.getAttribute('aria-label') ?? '', mode),sizeField,unitField);
  const valid = () => quality.validity.valid && (mode.value === 'resolution'
    ? lengthField.hidden || length.validity.valid : targetSize.validity.valid && budget() > 0);
  if (bySize) box.append(level);
  box.append(preview, settings, budgetSettings, field(discard.placeholder, discard), warning,
    element('span', 'muted', label(['仅处理嵌入的静态 PNG 和 JPEG。GIF、SVG、链接及锁定图片保留原样。', 'Only embedded static PNG and JPEG are supported. GIF, SVG, linked and locked pictures stay intact.'])));
  main.append(rail, box);
  const download = button(label(['导出副本', 'Export copies']), () => app.act(async () => {
    if (download.disabled) return;
    const selected = entries.filter(item => item.toggle.checked);
    const names = pictureExportNames(selected.map(item => ({
      name: stringValue(item.shape.name), part: item.resource,
    })), {});
    const files = Object.fromEntries(selected.map((item, i) => {
      const content = (item.result ?? item.original)?.url.split(',')[1];
      if (!content) throw new Error(label(['无法读取图片', 'Cannot read picture data']));
      return [itemAt(names, i), decodeBase64(content)];
    }));
    download.disabled = true;
    try { await exportImages(files) } finally { render() }
  }), undefined, 'flat-button');
  footer.append(summary, cancel, download, apply);
  dialog.append(header, main, error, footer, confirm, replace);

  function render() {
    const chosen = entries.filter(item => item.toggle.checked);
    const ready = chosen.filter(item => item.result && !item.pending);
    const original = new Map(entries.map(item => [item.resource, item.size]));
    const retained = new Set(entries.filter(item => !ready.includes(item)).map(item => item.resource));
    const before = [...original.values()].reduce((sum, size) => sum + size, 0);
    const after = ready.reduce((sum, item) => sum + (item.result?.bytes ?? 0), 0)
      + [...retained].reduce((sum, resource) => sum + (original.get(resource) ?? 0), 0);
    const pending = chosen.some(item => item.pending);
    summary.value = label(['已选 ' + chosen.length + ' 项', chosen.length + ' selected']) + ' · '
      + (pending ? label(['试算中…', 'Calculating…']) : label(['图片资源 ', 'Picture resources ']) + kb(before) + ' → ' + kb(after));
    const limited = mode.value !== 'resolution';
    const actual = chosen.reduce((sum,item)=>sum+(item.result?.bytes ?? item.size),0);
    const over = limited && !pending && valid() && (mode.value === 'total' ? actual > budget()
      : chosen.some(item => (item.result?.bytes ?? item.size) > budget()));
    if (limited && !pending && valid()) {
      summary.value += ' · ' + label(['选中合计 ', 'Selection total ']) + actual + ' B';
    }
    const failed = chosen.some(item => item.failed);
    apply.disabled = saving || pending || failed || !ready.length || !valid() || over;
    download.disabled = saving || pending || failed || !valid() || over || !chosen.length || chosen.some(item => !item.original);
    if (pending) summary.value += ' · ' + chosen.filter(entry => !entry.pending).length + ' / ' + chosen.length;
    warning.textContent = failed ? label(['请重试失败的图片，或取消勾选该位置。','Retry or uncheck failed pictures.']) : over ? label(['无法达到目标体积，保留原图。请提高上限。', 'Cannot meet the limit. Original images are retained.'])
      : discard.checked ? label(['仅删除勾选图片中裁剪框外的像素。应用后无法再扩大裁剪范围。', 'Pixels outside the selected crops will be discarded.']) : '';
    for (const item of entries) {
      item.row.classList.toggle('current', item === current);
      const status = item.reason || (item.pending ? label(['处理中…','Processing…']) : !item.toggle.checked ? ''
        : !valid() ? label(['等待参数','Set parameters']) : item.result ? '→ ' + kb(item.result.bytes) : label(['保留原图','Original']));
      item.detail.textContent = (item.original ? describe(item.original) : kb(item.size)) + (status ? ' · ' + status : '');
      item.row.lastElementChild?.toggleAttribute('hidden', !item.failed);
      const thumbnail = item.row.querySelector('img');
      if (list.classList.contains('slide-compress-tiles') && item.original) {
        const tile = thumbnail ?? element('img');
        tile.alt = '';
        tile.src = (item.result ?? item.original).url;
        if (!thumbnail) item.detail.before(tile);
      } else thumbnail?.remove();
      if (!item.pending && item.original && item.toggle.checked) item.row.dataset.outputBytes = String(item.result?.bytes ?? item.original.bytes);
      else delete item.row.dataset.outputBytes;
    }
    counter.textContent = current ? (entries.indexOf(current) + 1) + ' / ' + entries.length : '0 / ' + entries.length;
    preview.replaceChildren();
    if (!current) { preview.append(label(['没有匹配的图片', 'No matches'])); return }
    const item = current;
    const metadata = element('strong', '', item.name);
    metadata.title = item.resource;
    preview.append(metadata);
    if (item.failed || !item.original || item.pending) { preview.append(item.reason || label(['正在加载…', 'Loading…'])); return }
    const first = item.original, last = item.result ?? first;
    for (const [name, data] of [[label(['原图', 'Original']), first], [label(['预览', 'Preview']), last]] as const) {
      const figure = element('figure');
      const image = element('img');
      image.src = data.url;
      image.alt = name;
      figure.append(image, element('figcaption', '', name + ' · ' + describe(data)));
      preview.append(figure);
    }
    const count = entries.filter(entry => entry.resource === item.resource).length;
    preview.append(element('span', 'muted', label(['同源引用 ' + count + ' 处', count + ' references']) + ' · '
      + (item.reason || (item.result ? label(['节省 ', 'Saved ']) + (100 * (1 - last.bytes / first.bytes)).toFixed(1) + '%'
        : label(['体积未减小，保留原图', 'No size reduction, keep original'])))));
  }

  async function calculate() {
    const token = ++generation;
    if (!valid()) {
      for (const item of entries) item.pending = false;
      render();
      return;
    }
    const targets = entries.filter(item => !item.reason && (item === current || item.toggle.checked));
    const shared = mode.value === 'total' ? shareBudget(targets.filter(item=>item.toggle.checked), budget()) : undefined;
    for (const item of entries) item.pending = targets.includes(item);
    render();
    const fetched = new Map<string, Asset>();
    for (const item of targets) {
      try {
        const asset = fetched.get(item.resource) ?? await load(item.resource);
        if (generation !== token) return;
        fetched.set(item.resource, asset);
        const data = decodeBase64(asset.base64);
        const bitmap = await pictureBitmap(data, asset.mime);
        try {
          if (token !== generation) return;
          item.size = data.byteLength;
          item.original = { hash: sha256Hex(data), url: 'data:' + asset.mime + ';base64,' + asset.base64,
            bytes: item.size, width: bitmap.width, height: bitmap.height };
          const limit = mode.value === 'resolution' ? undefined : shared?.get(item) ?? budget();
          const result = limit === undefined
            ? encode(bitmap, item.shape, Number(dpi.value), Number(length.value), Number(quality.value), discard.checked, asset.mime)
            : data.byteLength <= limit && !discard.checked ? undefined
              : encodeToLimit(bitmap, item.shape, limit, Number(quality.value), discard.checked, asset.mime);
          if (result && (result.bytes < data.byteLength || result.erase)) item.result = result;
          else delete item.result;
        } finally { bitmap.close() }
      } catch {
        if (token !== generation) return;
        delete item.result;
        item.failed = true;
        item.reason = label(['无法处理此图片', 'Cannot process picture']);
        item.toggle.disabled = false;
      }
      item.pending = false;
      render();
    }
  }

  async function commit() {
    if (apply.disabled || saving) return;
    const commands = entries.flatMap(item => {
      if (!item.toggle.checked || !item.original || !item.result) return [];
      const target = { slideId: stringValue(item.slideId), shapeId: stringValue(item.shape.id) };
      const content = item.result.url;
      const updates: SlideCommand[] = [{ kind: 'presentation.replaceImage', ...target, sourceResource: item.resource,
        sourceHash: item.original.hash, mimeType: content.slice(5, content.indexOf(';')), dataBase64: content.slice(content.indexOf(',') + 1) }];
      if (item.result.erase) updates.push({ kind: 'presentation.setImageCrop', ...target, crop: { left: 0, right: 0, top: 0, bottom: 0 } });
      return updates;
    });
    saving = true;
    main.inert = true;
    apply.disabled = cancel.disabled = true;
    try { await save(commands); dialog.close() }
    catch (cause) {
      error.textContent = String(cause);
      saving = main.inert = cancel.disabled = false;
      render();
    }
  }
  function exit() {
    if (saving) return;
    if (!changed) { dialog.close(); return }
    main.inert = footer.inert = true;
    confirm.hidden = false;
    keep.focus();
  }
  filter.onchange = () => {
    for (const item of entries) item.row.hidden = item.size < Number(filter.value) * 1024;
    if (!current || current.row.hidden) current = entries.find(item => !item.row.hidden);
    void calculate();
  };
  for (const control of [dpi, length, quality, discard, mode, targetSize, unit]) control.oninput = () => {
    changed = true;
    level.value = '';
    const byResolution = mode.value === 'resolution';
    lengthField.hidden = !byResolution || dpi.value !== '0';
    sizeField.hidden = unitField.hidden = byResolution;
    dpi.disabled = length.disabled = !byResolution;
    for (const item of entries) delete item.result;
    void calculate();
  };
  dialog.onkeydown = event => {
    if (event.key !== 'Escape' || event.isComposing) return;
    event.preventDefault();
    event.stopPropagation();
    if (!replace.hidden) back.click();
    else if (confirm.hidden) exit();
    else keep.click();
  };
  dialog.oncancel = event => { event.preventDefault(); if (replace.hidden) exit(); else back.click() };
  const close = () => dialog.close();
  signal.addEventListener('abort', close, { once: true });
  dialog.onclose = () => {
    generation++;
    signal.removeEventListener('abort', close);
    dialog.remove();
  };
  document.body.append(dialog);
  if (bySize) {
    mode.value = 'each';
    dpi.disabled = length.disabled = lengthField.hidden = true;
    sizeField.hidden = unitField.hidden = false;
  }
  dialog.showModal();
  void calculate();
}
