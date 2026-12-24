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
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import { decodeBase64, officeLabel } from '@mokrew/workbench/ui/values';
import { pdfPageRange } from '@mokrew/document/ui/page-range';
import type { PdfOcrBox } from './pdf-ocr-panel.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Selection = { page: number; total: number; pages: number[]; image?: string; region?: PdfOcrBox };
export type ScanFilter = { turn: number; deskew: number; ink: string; clearPaper: boolean; quality?: number };
type Statistics = { originalBytes: number; outputBytes: number; removed: number };
export type ScanPreview = Statistics & { before: string; after: string; beforeSize: number[]; afterSize: number[] };
export type ScanPrepared = Statistics & { edits: Record<string, unknown>[] };
export type ScanExport = { name: string; mimeType: string; base64: string; entries: string[]; width?: number; height?: number };
type Source = { page: number; image?: string; region?: PdfOcrBox };
type Service = {
  selection(): Selection;
  revision(): number;
  preview(source: Source, filter: ScanFilter, signal: AbortSignal): Promise<ScanPreview>;
  prepare(source: Source, filter: ScanFilter, signal: AbortSignal): Promise<ScanPrepared>;
  apply(edits: Record<string, unknown>[], revision: number): Promise<void>;
  pageOutput(pages:number[],template:string):void;
  export(pages: number[], imageGrouping: string, template: string, signal: AbortSignal): Promise<ScanExport>;
};

export function createPdfScanPanel(app: Workbench, service: Service) {
  const local = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const root = element('div', 'pdf-scan-panel');
  const lifetime = new AbortController();
  const pick = (label: string, choices: [string, string][]) => {
    const select = element('select');
    select.setAttribute('aria-label', label);
    select.append(...choices.map(([value, title]) => new Option(title, value)));
    return {wrapper:field(label, select),select};
  };
  const numeric = (label: string, value: string, min: number, max: number, step = 1) => {
    const control = input(label, value, 'number');
    control.min = String(min);
    control.max = String(max);
    control.step = String(step);
    control.setAttribute('aria-label', label);
    return control;
  };
  const rangeLabel = local('页码范围', 'Page range');
  const range = input(rangeLabel, '');
  range.setAttribute('aria-label', rangeLabel);
  let customRange = false;
  range.addEventListener('input', () => { customRange = Boolean(range.value.trim()); });
  const {wrapper:rotationField,select:rotation}=pick(local('页面旋转', 'Page rotation'), ['0', '90', '180', '270'].map(value => [value, value + '°']));
  const deskewLabel = local('纠偏角度', 'Deskew angle');
  const deskew = numeric(deskewLabel, '0', -15, 15, .1);
  const {wrapper:paperField,select:paper}=pick(local('去除扫描底色','Remove paper tint'),[
    ['keep',local('关闭','Off')],['clear',local('浅色纸张与阴影','Paper and light shadows')],
  ]);
  const {wrapper:inkField,select:ink}=pick(local('去除标记', 'Remove marks'), [
    ['none', local('关闭', 'Off')], ['blue', local('蓝色', 'Blue')], ['red', local('红色', 'Red')],
    ['green', local('绿色', 'Green')], ['dark', local('选区内深色笔迹', 'Dark marks in selected region')],
  ]);
  const scope = element('div', 'muted');
  const qualityLabel = local('JPEG 质量', 'JPEG quality');
  const quality = numeric(qualityLabel, '', 25, 95);
  quality.placeholder = local('留空为无损', 'Empty for lossless');
  const templateLabel = local('文件名模板', 'Filename pattern');
  const template = input(templateLabel, '{name}-{page}');
  template.setAttribute('aria-label', templateLabel);
  template.maxLength = 120;
  const hint = element('div', 'muted', '{name} · {page} · {index} · {image}');
  const status = element('div', 'muted');
  status.setAttribute('role', 'status');
  let busy = false;
  let dialog: HTMLDialogElement | undefined;
  const inputs = [range, rotation, deskew, paper, ink, quality, template];
  const taskButton = (label: string, icon: string, run: (signal: AbortSignal) => Promise<void>) =>
    textButton(label, () => app.act(() => task(run)), icon);
  let pending:AbortController|undefined;
  const cancelPreview=()=>{
    pending?.abort();
    pending=undefined;
  };
  for(const control of inputs)control.addEventListener('input',cancelPreview);
  const preview=textButton(local('预览校正', 'Preview correction'),()=>app.act(async()=>{
    if(busy)return;
    cancelPreview();
    const controller=new AbortController();
    pending=controller;
    const signal=AbortSignal.any([lifetime.signal,controller.signal]);
    const selection=service.selection();
    const revision=service.revision();
    status.textContent='';
    try {
      const result=await service.preview(selection,readFilter(),signal);
      if(signal.aborted || controller!==pending)return;
      const current=service.selection();
      if(service.revision()!==revision || current.page!==selection.page || current.image!==selection.image
        || JSON.stringify(current.region)!==JSON.stringify(selection.region))throw changed();
      showPreview(selection.page,result);
    } catch(error) {
      if(!signal.aborted)status.textContent=error instanceof Error?error.message:String(error);
    } finally {
      if(controller===pending)pending=undefined;
    }
  }),'eye');
  const apply = taskButton(local('应用到指定页', 'Apply to page range'), 'check', async signal => {
    const selection = service.selection();
    const chosen = readPages(selection);
    const filter = readFilter();
    const currentOnly = chosen.length === 1 && chosen[0] === selection.page;
    if (filter.ink === 'dark' && (!currentOnly || !selection.region)) {
      throw new Error(local('请在单页上框选要去除的深色笔迹', 'Select the dark marks on one page before applying this filter'));
    }
    if (filter.ink !== 'none' && selection.region && !currentOnly) {
      throw new Error(local('框选笔迹后只能应用到当前页。清除选区后可批量去除颜色标记。', 'Apply the selected region to the current page. Clear the selection to process colored marks across a range.'));
    }
    const revision = service.revision();
    const edits: Record<string, unknown>[] = [];
    let imageDataLength = 0;
    for (const page of chosen) {
      signal.throwIfAborted();
      if (service.revision() !== revision) throw changed();
      status.textContent = local('正在处理第 ', 'Processing page ') + page;
      const result = await service.prepare(page === selection.page ? selection : { page }, filter, signal);
      for (const edit of result.edits) {
        imageDataLength += typeof edit.dataBase64 === 'string' ? edit.dataBase64.length : 0;
        if (imageDataLength > 120 * 1024 * 1024) throw new Error(local('请选择更小的页码范围', 'Choose a smaller page range'));
        edits.push(edit);
      }
    }
    if (!edits.length) throw new Error(local('请选择一项扫描校正', 'Choose a scan correction'));
    signal.throwIfAborted();
    await service.apply(edits, revision);
    status.textContent = local('已应用到 ', 'Applied to ') + chosen.length + local(' 页', ' pages');
  });
  const {wrapper:groupingField,select:grouping}=pick(local('原图提取方式','Extract images by'),[
    ['resource',local('按资源去重','Unique resource')],
    ['occurrence',local('按出现位置','Every placement')],
  ]);
  const explanation=element('p','muted',local(
    '按资源时，同一原图在整个范围内只导出一次。按出现位置时，每处各导出一张。原图保留像素尺寸及透明蒙版，页面图像包含当前裁剪和排版。',
    'A resource is saved once across all selected pages, or once per placement. Embedded images keep their pixel dimensions and masks. Page images include crops and layout.'));
  const extract = taskButton(local('提取原图', 'Extract embedded images'), 'image', download);
  const render = taskButton(local('导出页面图像', 'Export page images'), 'download', async () => service.pageOutput(readPages(service.selection()),template.value));

  const filters = element('div', 'pdf-scan-fields');
  filters.append(rotationField, field(deskewLabel, deskew), paperField, inkField, field(qualityLabel, quality));
  const actions = element('div', 'pdf-scan-actions');
  actions.append(preview, apply);
  const exports = element('div', 'pdf-scan-actions');
  exports.append(extract, render);
  const purpose=element('p','muted pdf-scan-purpose',local('纠偏角度只校正图像像素。页面旋转永久改变页面方向，阅读时旋转视图仅临时生效。校正不会把整页原生文字转成图片。',
    'Deskew corrects image pixels. Page rotation is permanent, while view rotation is temporary. Native text remains text.'));
  const compression=element('p','muted pdf-compress-purpose',local('JPEG 压缩仅重新编码选中图像，不降低像素尺寸。填写质量值会有损重编码，留空为无损。应用会更改当前文档，建议先另存副本。清理未使用资源在转换页单独导出。',
    'JPEG compression re-encodes the selected image at the same dimensions. Quality values are lossy. Leave blank for lossless. Apply changes the open document. Save a copy first. Export unused-resource cleanup separately from Convert.'));
  root.append(field(rangeLabel, range), purpose,filters, compression,scope, actions, field(templateLabel, template), hint, groupingField, explanation, exports, status);

  function update() {
    const selection = service.selection();
    if (!customRange && !busy) range.value = (selection.pages.length ? selection.pages : [selection.page]).join(', ');
    scope.textContent = selection.region
      ? local('去除标记时使用当前框选区域。', 'Mark removal uses the current region.')
      : local('可在页面上框选笔迹区域。', 'Select a region on the page to limit mark removal.');
    for (const control of [...inputs, preview, apply, extract, render]) control.disabled = busy;
  }

  function changed() {
    return new Error(local('PDF 已修改，请重新预览或应用校正', 'The PDF changed. Preview or apply the correction again.'));
  }

  function readPages(selection: Selection) {
    const pages = pdfPageRange(range.value, selection.total);
    if (!pages.length) throw new Error(local('请输入有效的页码范围', 'Enter a valid page range'));
    return pages;
  }

  function readFilter(): ScanFilter {
    if (![deskew, quality].every(control => control.checkValidity())) {
      throw new Error(local('请输入范围内的校正数值', 'Enter correction values within the allowed range'));
    }
    return { turn: Number(rotation.value), deskew: Number(deskew.value), ink: ink.value, clearPaper: paper.value==='clear',
      ...(quality.value ? { quality: Number(quality.value) } : {}) };
  }

  async function task(run: (signal: AbortSignal) => Promise<void>) {
    if (busy) return;
    cancelPreview();
    busy = true;
    status.textContent = '';
    update();
    try { await run(lifetime.signal); }
    catch (error) {
      if (!lifetime.signal.aborted) status.textContent = error instanceof Error ? error.message : String(error);
    } finally { busy = false; update(); }
  }

  function showPreview(page: number, result: ScanPreview) {
    dialog?.close();
    const opened = element('dialog', 'pdf-scan-preview');
    dialog = opened;
    const title = local('扫描校正预览', 'Scan correction preview') + ' · ' + page;
    opened.setAttribute('aria-label', title);
    opened.dataset.removed = String(result.removed);
    opened.dataset.originalBytes = String(result.originalBytes);
    opened.dataset.outputBytes = String(result.outputBytes);
    const header = element('header');
    header.append(element('strong', '', title), button(local('关闭预览', 'Close preview'), () => opened.close(), 'x'));
    const images = element('div', 'pdf-scan-comparison');
    const figure = (side: 'before' | 'after', caption: string) => {
      const wrapper = element('figure');
      const image = element('img');
      image.alt = caption;
      image.dataset.side = side;
      image.src = 'data:image/png;base64,' + result[side];
      wrapper.append(element('figcaption', '', caption), image);
      return wrapper;
    };
    images.append(figure('before', local('原页', 'Original page')), figure('after', local('校正后', 'Corrected page')));
    opened.append(header, images);
    if (result.originalBytes) {
      const size = (value: number) => (value / 1024).toLocaleString(undefined, { maximumFractionDigits: 1 }) + ' KiB';
      opened.append(element('footer', 'muted', local('选中图像大小', 'Scan image size') + ' · '
        + size(result.originalBytes) + ' → ' + size(result.outputBytes)));
    }
    opened.addEventListener('close', () => { opened.remove(); if (dialog === opened) dialog = undefined; }, { once: true });
    document.body.append(opened);
    opened.showModal();
  }

  async function download(signal: AbortSignal) {
    const data = await service.export(readPages(service.selection()), grouping.value, template.value, signal);
    signal.throwIfAborted();
    const bytes = decodeBase64(data.base64);
    const url = URL.createObjectURL(new Blob([bytes], { type: data.mimeType }));
    const file = element('a');
    file.href = url;
    file.download = data.name;
    file.click();
    setTimeout(() => URL.revokeObjectURL(url), 2000);
    status.textContent = local('已导出 ', 'Exported ') + data.entries.length + local(' 张图像', ' images');
  }

  update();
  return { root, update, dispose() { lifetime.abort(); dialog?.close(); } };
}
