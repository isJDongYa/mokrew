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
import { list, reader, shape, text as checkedText } from '@mokrew/contracts/response-checks';
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type { SheetSelection } from './sheet-workbench.js';
import { sheetAddress, sheetColumn } from '@mokrew/document/sheet-layout';
import type { PrintedPage } from '@mokrew/contracts/document-engine';
import { downloadPrintedFile, exportOfficePdf, officePdfBytes, printOfficePages, printPdfBase64, type PrintedImage, type PrintPreviews } from '@mokrew/document/ui/office-print';
import { pdfPageRange } from '@mokrew/document/ui/page-range';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { button, element } from '@mokrew/workbench/ui/elements';
import { decodeBase64, officeLabel, type Caption, type PrintablePage } from '@mokrew/workbench/ui/values';
import { stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { openSheetPrintOutput } from './sheet-print-output.js';
import { sheetPrintSeries, sheetPrintReader, type PrintSource } from './sheet-print-series.js';
import { resolveSheetPaper, sheetPaper } from './sheet-print-view.js';

export type SheetPrintAction =
  | { kind: 'preview' }
  | { kind: 'export'; format: 'pdf' | 'png' }
  | { kind: 'pdf' | 'print'; scope: string; range?: string; parity?: 'odd' | 'even' };

type WorkbookOutput = PrintSource & {
  app: Workbench;
  previews: PrintPreviews;
  signal: AbortSignal;
  name: string;
  sheets: Fields[];
  index: number;
  target?: SheetSelection;
  resource: (id: string) => Promise<string>;
  focus(): void;
  locate(sheetId: string, cell: string): void;
};

export async function printWorkbook(session: WorkbookOutput, action: SheetPrintAction) {
  const { app, signal, name: itemName, revision, resource: pictureUrl, target } = session;
  const local = (caption: Caption) => officeLabel(app, caption);
  const current = session.sheets[session.index];
  if (!current) return;
  const selection = target?.sheet === current.id ? target?.range : undefined;
  const selectedAddress = target?.sheet === current.id ? target?.cell : undefined;
  const visible = session.sheets.filter(value => value.state !== 'hidden' && value.state !== 'veryHidden'
    && (value.kind === 'worksheet' || value.kind === undefined));
  const pages: PrintablePage[] = [];
  const { read, check } = sheetPrintReader(session, local(['工作簿已变化，请重新预览', 'Workbook changed. Reopen print preview.']));
  const seriesFor = (source: Fields, active: AbortSignal, range?: string) =>
    sheetPrintSeries(fields => read(fields, active), text(source.id), range);

  if (action.kind === 'print' || action.kind === 'pdf') {
    const { kind, scope, range = '', parity } = action;
    const selected = scope === 'selection' ? selection : undefined;
    if (scope === 'selection' && !selected) throw new Error(local(['请先选择区域', 'Select a range first']));
    const records: { start: number; count: number; page: (index: number) => Promise<Fields>; }[] = [];
    let total = 0;
    for (const source of scope === 'workbook' ? visible : [current]) {
      const series = await seriesFor(source, signal, selected);
      records.push({ ...series, start: total });
      total += series.count;
    }
    const numbers = (range.trim() ? pdfPageRange(range, total, total) : Array.from({ length: total }, (_, i) => i + 1))
      .filter(page => !parity || page % 2 === (parity === 'odd' ? 1 : 0));
    if (!numbers.length) throw new RangeError(local(['请选择有效的导出页码', 'Choose valid page numbers']));
    for (const n of numbers) {
      const series = records.find(v => n > v.start && n <= v.start + v.count);
      if (!series) throw new Error('Invalid worksheet print page');
      const page = sheetPaper(await series.page(n - series.start));
      const node = await resolveSheetPaper(page, pictureUrl);
      check(signal);
      pages.push({ node, width: page.width, height: page.height });
    }
    if (kind === 'print') {
      try { await printOfficePages(itemName, pages) }
      finally { session.focus() }
      return;
    }
    const progress = element('dialog', 'spreadsheet-print-preview sheet-export-progress');
    const cancel = new AbortController();
    const title = local(['正在导出 PDF', 'Exporting PDF']);
    progress.setAttribute('aria-label', title);
    progress.append(element('strong', '', title + ' · ' + pages.length), button(app.tr('cancel'), () => progress.close()));
    progress.addEventListener('close', () => cancel.abort(), { once: true });
    window.document.body.append(progress);
    progress.showModal();
    try {
      await exportOfficePdf('sheet', itemName, pages, AbortSignal.any([signal, cancel.signal]));
    } finally {
      progress.close();
      progress.remove();
      session.focus();
    }
    return;
  }

  const exportOptions = (signal: AbortSignal, scope: string) => openSheetPrintOutput({
    name: itemName, pages, scope, ...optionalField('selection', selection), current, visible, resource: pictureUrl, signal,
    t: (zh, en) => local([zh, en]), read,
  }, action.kind === 'export' ? action.format : undefined);
  if (action.kind === 'export') { exportOptions(signal, 'sheet'); return }
  const output = session.previews.open(async () => {
    check(output.signal);
    await printOfficePages(itemName, pages);
  }, { close(active) { if (active) session.focus() } });
  output.dialog.classList.add('spreadsheet-print-preview');
  let fitMode: 'width' | 'page' = 'width';
  const resizePage = (holder: HTMLElement, surface: HTMLElement, page: PrintablePage) => {
    const width = Math.max(1, output.sheets.clientWidth - 28);
    const height = Math.max(1, output.sheets.clientHeight - 28);
    const scale = Math.min(1, width / page.width, fitMode === 'page' ? height / page.height : 1);
    holder.style.width = page.width * scale + 'px';
    holder.style.height = page.height * scale + 'px';
    surface.style.setProperty('--sheet-paper-scale', String(scale));
  };
  const resizePages = () => {
    [...output.sheets.children].forEach((holder, index) => {
      const page = pages[index];
      const surface = holder.firstElementChild;
      if (page && holder instanceof HTMLElement && surface instanceof HTMLElement) resizePage(holder, surface, page);
    });
  };
  const sizes = new ResizeObserver(resizePages);
  sizes.observe(output.sheets);
  output.signal.addEventListener('abort', () => sizes.disconnect(), { once: true });
  const scopeSelect = element('select', 'office-select');
  scopeSelect.setAttribute('aria-label', local(['打印范围', 'Print range']));
  scopeSelect.append(new Option(local(['当前工作表', 'Active worksheet']), 'sheet'),
    new Option(local(['整个工作簿', 'Entire workbook']), 'workbook'));
  if (selection) scopeSelect.append(new Option(local(['所选区域', 'Selection']), 'selection'));
  const exportPdf = button(local(['导出 PDF', 'Export PDF']), () => app.act(async () => {
    check(output.signal);
    await exportOfficePdf('sheet', itemName, pages, output.signal);
  }), 'file-down');
  const exportSettings = button(local(['输出设置', 'Export settings']), () => exportOptions(output.signal, scopeSelect.value), 'sliders-horizontal');
  const exportImage = button(local(['导出选区图像', 'Export selection as image']), () => app.act(async () => {
    if (!selection || scopeSelect.value !== 'selection') return;
    const result = await read({ view: 'print', sheet: current.id, page: 1, range: selection, image: true }, output.signal);
    const page = sheetPaper(result);
    const node = await resolveSheetPaper(page, pictureUrl);
    await exportSheetSelectionImage(itemName, selection, { node, width: page.width, height: page.height }, output.signal,
      async (base64, plan, signal) => {
        const result = await read({ view: 'sheet-print-images', revision, base64, plan }, signal);
        const readImages = reader(list(shape<PrintedImage>({ base64: checkedText, label: checkedText })), 'worksheet images');
        return readImages(result.images);
      });
  }), 'image');
  const widthFit = button(local(['适合宽度', 'Fit width']), () => fit('width'), 'move-horizontal');
  const pageFit = button(local(['适合整页', 'Fit page']), () => fit('page'), 'maximize');
  function fit(value: 'width' | 'page') {
    const visible = activePaper();
    fitMode = value;
    output.dialog.dataset.printFit = value;
    widthFit.setAttribute('aria-pressed', String(value === 'width'));
    pageFit.setAttribute('aria-pressed', String(value === 'page'));
    resizePages();
    visible?.scrollIntoView({ block: 'start' });
  }
  widthFit.setAttribute('aria-pressed', 'true');
  pageFit.setAttribute('aria-pressed', 'false');
  function activePaper() {
    const box = output.sheets.getBoundingClientRect();
    const visible = [...output.sheets.children].filter(node=>node instanceof HTMLElement).map(node => ({ element: node, box: node.getBoundingClientRect() }));
    return visible.find(item => item.box.bottom > box.top + 16)?.element;
  }
  const locateGrid = button(local(['定位到该页网格', 'Go to this page in the grid']), () => {
    const visible = activePaper();
    const destination = visible?.dataset.cell;
    const sheetId = visible?.dataset.sheetId;
    if (destination && sheetId) {
      output.dialog.close();
      session.locate(sheetId, destination);
    }
  }, 'locate-fixed');
  output.toolbar.insertBefore(scopeSelect, output.progress);
  output.toolbar.insertBefore(widthFit, output.progress);
  output.toolbar.insertBefore(pageFit, output.progress);
  output.toolbar.insertBefore(locateGrid, output.progress);
  output.toolbar.style.flexWrap='wrap';
  output.toolbar.insertBefore(exportSettings, output.print);
  output.toolbar.insertBefore(exportImage, output.print);
  output.toolbar.insertBefore(exportPdf, output.print);
  const gridAddress = selectedAddress && sheetAddress(selectedAddress);
  let controller: AbortController | undefined;
  const load = async () => {
    controller?.abort();
    controller = new AbortController();
    const signal = AbortSignal.any([session.signal, controller.signal, output.signal]);
    const selected = scopeSelect.value;
    output.dialog.dataset.printFit = fitMode;
    exportImage.hidden = selected !== 'selection';
    let closestPaper: HTMLElement | undefined;
    pages.length = 0;
    output.sheets.replaceChildren();
    output.progress.textContent = local(['正在生成页面…', 'Rendering pages…']);
    output.print.disabled = exportPdf.disabled = exportImage.disabled = exportSettings.disabled = locateGrid.disabled = true;
    try {
      for (const source of selected === 'workbook' ? visible : [current]) {
        const series = await seriesFor(source, signal, selected === 'selection' ? selection : undefined);
        for (let index = 1; index <= series.count; index++) {
          const page = sheetPaper(await series.page(index));
          check(signal);
          const node = await resolveSheetPaper(page, pictureUrl);
          check(signal);
          node.dataset.sheet = text(source.name);
          node.dataset.pageNumber = String(page.number);
          const printable = { node, width: page.width, height: page.height };
          pages.push(printable);
          const holder = element('div', 'spreadsheet-print-page');
          const start = page.gridStart ?? { row: page.rows[0]?.index ?? 1, column: page.columns[0]?.index ?? 1 };
          holder.dataset.sheetId = text(source.id);
          holder.dataset.cell = sheetColumn(start.column) + start.row;
          const copy = node.cloneNode(true);
          if (!(copy instanceof HTMLElement)) continue;
          resizePage(holder, copy, printable);
          holder.append(copy);
          output.sheets.append(holder);
          const end = page.gridEnd;
          if (!closestPaper && gridAddress && end
            && gridAddress.row >= start.row && gridAddress.row <= end.row
            && gridAddress.column >= start.column && gridAddress.column <= end.column) closestPaper = holder;
          output.progress.textContent = String(pages.length);
        }
      }
      output.print.disabled = exportPdf.disabled = exportImage.disabled = exportSettings.disabled = locateGrid.disabled = !pages.length;
      if (selected === 'sheet') closestPaper?.scrollIntoView({ block: 'start' });
    } catch (error) {
      if (signal.aborted) return;
      output.progress.textContent = error instanceof Error ? error.message : String(error);
    }
  };
  scopeSelect.addEventListener('change', () => void load(), { signal: output.signal });
  void load();
  await output.closed;
}

async function exportSheetSelectionImage(name: string, range: string, page: PrintablePage, signal: AbortSignal,
  render: (pdf: string, plan: PrintedPage[], signal: AbortSignal) => Promise<PrintedImage[]>): Promise<void> {
  const width = Math.max(72, Math.round(page.width));
  const height = Math.max(72, Math.round(page.height));
  const bytes = await officePdfBytes('sheet', name, [page], signal);
  const images = await render(await printPdfBase64(bytes), [{ label: '1', width, height }], signal);
  signal.throwIfAborted();
  const output = images[0];
  if (!output) throw new Error('Spreadsheet image output is empty.');
  let result = decodeBase64(output.base64);
  if (page.width < 72 || page.height < 72) {
    const bitmap = await createImageBitmap(new Blob([new Uint8Array(result)], { type: 'image/png' }));
    const clipped = element('canvas');
    clipped.width = Math.max(1, Math.round(bitmap.width * Math.min(1, page.width / width)));
    clipped.height = Math.max(1, Math.round(bitmap.height * Math.min(1, page.height / height)));
    clipped.getContext('2d')?.drawImage(bitmap, 0, 0);
    bitmap.close();
    result = decodeBase64(itemAt(clipped.toDataURL('image/png').split(',', 2),1));
  }
  downloadPrintedFile(name.replace(/\.[^.]+$/u, '') + '-' + range.replace(/[^A-Z\d]+/giu, '-') + '.png', 'image/png', result);
}
