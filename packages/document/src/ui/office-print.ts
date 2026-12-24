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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { downloadFile } from '@mokrew/workbench/ui/download';
import type { PrintablePage } from '@mokrew/workbench/ui/values';
import { zipSync } from 'fflate';
import { button, element } from '@mokrew/workbench/ui/elements';

import { blobBase64, officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type PreviewEvents = { close?(current: boolean): void; detach?(): boolean };
export type PrintPreviews = ReturnType<typeof createPrintPreviews>;

// One owner per editor view. A queued close event belongs to the dialog
// that produced it, even if the user has already opened another preview.
export function createPrintPreviews(app: Workbench) {
  let current: { dialog: HTMLDialogElement; events: PreviewEvents } | undefined;
  function own(dialog: HTMLDialogElement, events: PreviewEvents = {}) {
    const entry = current = { dialog, events };
    dialog.addEventListener('close', () => {
      const active = current === entry;
      if (active) current = undefined;
      events.close?.(active);
    }, { once: true });
  }
  function open(printAction: () => Promise<void>, events: PreviewEvents = {}) {
    const local = (caption: Caption) => officeLabel(app, caption);
    const dialog = element('dialog', 'office-print-preview');
    const toolbar = element('div', 'panel-toolbar');
    const sheets = element('div', 'office-print-sheets');
    const title = app.tr('printPreview');
    const progress = element('span', '', local(['正在生成页面…', 'Rendering pages…']));
    progress.setAttribute('role', 'status');
    const print = button(local(['打印', 'Print']), () => app.act(printAction), 'printer');
    print.disabled = true;
    dialog.setAttribute('aria-label', title);
    const controller = new AbortController();
    const cancel = () => controller.abort();
    dialog.addEventListener('cancel', cancel, { once: true });
    toolbar.append(element('span', '', title), element('span', 'spacer'), progress, print,
      button(app.tr('close'), () => { cancel(); dialog.close() }, 'x'));
    dialog.append(toolbar, sheets);
    const closed = new Promise<void>(resolve => own(dialog, {
      ...optionalField('detach', events.detach),
      close(active) {
        cancel();
        dialog.remove();
        resolve();
        events.close?.(active);
      },
    }));
    window.document.body.append(dialog);
    dialog.showModal();
    return { dialog, toolbar, sheets, progress, print, closed, signal: controller.signal };
  }
  return {
    get visible() { return current?.dialog.open === true; },
    own, open,
    dispose() {
      const entry = current;
      if (!entry?.dialog.open) return;
      // Only the format that accepted the output may keep its dialog alive.
      if (!entry.events.detach?.()) entry.dialog.close();
      else current = undefined;
    },
  };
}

const printableCss = `
  * { box-sizing: border-box; -webkit-print-color-adjust: exact; print-color-adjust: exact }
  @page { margin: 0 }
  body { margin: 0; background: white; color: #222; font: 14px/1.35 system-ui, sans-serif }
  .print-page { break-after: page; margin: 0; overflow: hidden; }
  .print-page:last-child { break-after: auto }
  .office-page { position: relative; padding: var(--page-top,20px) var(--page-right,20px) var(--page-bottom,20px) var(--page-left,20px); white-space: pre-wrap; overflow-wrap: anywhere }
  .word-page-story { position: absolute; inset-inline: var(--page-left, 20px) var(--page-right, 20px) }
  .office-page p { margin: .36em 0 }
  .word-list-marker[data-list-marker]::before { content: attr(data-list-marker) }
  .office-page .word-hanging-punctuation { margin-inline-start:-1ic; position:relative; inset-inline-start:1ic }
  .office-page .word-hanging-punctuation::after { content:"\\3000"; white-space:pre-wrap; letter-spacing:0 }
  .word-run { font-size: var(--run-size) }
  [data-word-line-rule="exact"] .word-run { line-height: 0 }
  [data-word-line-rule="atLeast"] .word-run { line-height: normal }
  .grid-table, .office-slide-table { border-collapse: collapse }
  .grid-table td, .grid-table th, .office-slide-table td { border: 1px solid #ccd8e1; padding: 2px 4px }
  .slide-surface { position: relative; width: 100%; overflow: hidden; container-type: inline-size }
  .slide-shape { overflow: hidden; font-size: 1.5cqw }
  .slide-text-box { display: flex; flex-direction: column; width: 100%; height: 100% }
  .slide-text-paragraph { position: relative; flex: none }
  .slide-paragraph-marker { text-indent: 0 }
  .slide-picture-frame, .slide-picture-outline { position: absolute; inset: 0; border-radius: inherit }
  .slide-picture-frame { overflow: hidden }
  .slide-picture-frame > img { position: absolute; inline-size: 100%; block-size: 100%; max-width: none; max-height: none; object-fit: fill; margin: 0 }
  .office-slide-table, .office-chart, .slide-shape > img { width: 100%; height: 100% }
  .sheet-paper-surface { position: relative; overflow: hidden }
  .sheet-paper-content { position: absolute; display: flex }
  .sheet-paper-heading { position: absolute; inset-inline: 10%; text-align: center; font-size: 12px }
  .sheet-paper-heading:has(.sheet-paper-heading-zone) { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 4px }
  .sheet-paper-heading-zone { min-width: 0; overflow: hidden; white-space: pre-wrap }
  .sheet-paper-grid { border-collapse: separate; border-spacing: 0; table-layout: fixed; font-size: 11px }
  .sheet-paper-grid th { background: #eceff3; color: #4b5568 }
  .sheet-paper-surface[data-monochrome] .sheet-paper-grid th { background: #eee; color: #555 }
  .sheet-paper-grid td, .sheet-paper-grid th { position: relative; padding: 0; line-height: 1.15; white-space: nowrap; overflow: hidden }
  .worksheet-cell-content, .worksheet-cell-diagonal { position: absolute; inset: 0; overflow: hidden }
  .worksheet-cell-diagonal { width: 100%; height: 100% }
  .worksheet-cell-text { position: absolute; white-space: pre; line-height: 1.15 }
  .worksheet-cell-image { display: block; width: 100%; height: 100%; object-fit: contain }
  .sheet-paper-grid[data-lines="false"] td { border-color: transparent }
  img { max-width: 100%; object-fit: contain }
`;

export function printableClone(source: HTMLElement): HTMLElement {
  const clone = source.cloneNode(true);
  if (!(clone instanceof (source.ownerDocument.defaultView?.HTMLElement ?? HTMLElement))) {
    throw new TypeError('Expected an HTML print surface');
  }
  clone.hidden = false;
  const sourceCanvases = [...source.querySelectorAll('canvas')];
  clone.querySelectorAll('canvas').forEach((canvas, index) => {
    const image = element('img', canvas.className);
    image.src = itemAt(sourceCanvases, index).toDataURL();
    canvas.replaceWith(image);
  });
  return clone;
}

const wordPrintCss = `
  @page { margin: 0 }
  .word-print-output { display: block; block-size: auto; overflow: visible; background: white; color-scheme: light }
  .word-print-output * { -webkit-print-color-adjust: exact; print-color-adjust: exact }
  .word-print-output .print-page { break-after: page; margin: 0; overflow: hidden }
  .word-print-output .print-page:last-child { break-after: auto }
  .word-print-output .office-slide-print-paper { margin: 0; box-shadow: none }
`;

function mountPrintPages(target: HTMLElement, pages: readonly PrintablePage[], preserveSize: boolean, slides = false): string {
  const paperSizes = new Map<string, string>();
  const doc = target.ownerDocument;
  for (const page of pages) {
    const width = Math.max(72, preserveSize ? page.width : Math.round(page.width));
    const height = Math.max(72, preserveSize ? page.height : Math.round(page.height));
    const size = `${width}px ${height}px`;
    const identifier = paperSizes.get(size) ?? `sheet${paperSizes.size + 1}`;
    paperSizes.set(size, identifier);
    const sheet = doc.createElement('div');
    sheet.className = 'print-page';
    sheet.style.width = `${width}px`;
    sheet.style.minHeight = `${height}px`;
    sheet.style.setProperty('page', identifier);
    // Snapshot slide canvases and reveal single-view sheets in the same copy.
    // Keep the preview attached, including when mounting into a print iframe.
    sheet.append(slides ? printableClone(page.node) : doc.importNode(page.node, true));
    target.append(sheet);
  }
  return [...paperSizes].map(([size, name]) => `@page ${name} { size: ${size}; margin: 0 }`).join('\n');
}

export function printWithDevice(format: 'pdf' | 'slide', name: string, pages: readonly PrintablePage[], signal: AbortSignal, deviceName: string) {
  return withPrintPages(name, pages, signal, async () => {
    if (!window.mokrew?.wordPrint) throw new Error('Desktop printing is unavailable.');
    return window.mokrew.wordPrint({ deviceName, copies: 1, collate: true, duplex: 'simplex', background: true }, format);
  }, format);
}

export async function withPrintPages<T>(name: string, pages: readonly PrintablePage[], signal: AbortSignal,
  action: () => Promise<T>, format: 'word' | 'sheet' | 'slide' | 'pdf', prepare?: (root: HTMLElement) => void): Promise<T> {
  signal.throwIfAborted();
  const word = format === 'word' || format === 'slide';
  const output = element('div', 'office-print-export ' + (word ? 'word-print-output ' : '') + format + '-print-export');
  output.setAttribute('aria-hidden', 'true');
  const paperRules = mountPrintPages(output, pages, word || format === 'pdf', format === 'slide');
  prepare?.(output);
  const style = element('style');
  style.textContent = `
    @media screen { .office-print-export { display: none !important } }
    @media print {
      body:has(> .office-print-export) { display: block; block-size: auto; overflow: visible; background: white }
      body:has(> .office-print-export) > :not(.office-print-export) { display: none !important }
      body:has(> .office-print-export) > dialog::backdrop { display: none !important }
      ${word ? wordPrintCss : printableCss}
      ${paperRules}
    }
  `;
  const oldTitle = document.title;
  document.title = name;
  document.head.append(style);
  document.body.append(output);
  try {
    await Promise.allSettled([...output.querySelectorAll('img')].map(image => image.decode()));
    await document.fonts.ready;
    signal.throwIfAborted();
    return await action();
  } finally {
    output.remove();
    style.remove();
    document.title = oldTitle;
  }
}

export type PrintedImage = { base64: string; label: string };

export function printPdfBase64(bytes: Uint8Array) {
  return blobBase64(new Blob([new Uint8Array(bytes)], { type: 'application/pdf' }));
}

export function downloadPrintedFile(name: string, mimeType: string, bytes: Uint8Array) {
  downloadFile(new Blob([new Uint8Array(bytes)], { type: mimeType }), name);
}

type PdfSource = 'slide' | 'sheet';

export async function officePdfBytes(format: PdfSource, name: string, pages: readonly PrintablePage[], signal: AbortSignal) {
  const bridge = window.mokrew;
  if (!bridge?.wordPrintPdf || !pages.length) {
    throw new Error(format === 'sheet' ? 'Spreadsheet PDF output is unavailable.' : 'Presentation PDF output is unavailable.');
  }
  return withPrintPages(name, pages, signal, () => bridge.wordPrintPdf(), format);
}

export async function exportOfficePdf(format: PdfSource, name: string, pages: readonly PrintablePage[], signal: AbortSignal) {
  const bytes = await officePdfBytes(format, name, pages, signal);
  if (!signal.aborted) downloadPrintedFile(name.replace(/\.[^.]+$/u, '') + '.pdf', 'application/pdf', bytes);
}

export async function printOfficePages(name: string, pages: readonly PrintablePage[], fonts: readonly FontFace[] = [],
  format?: 'word' | 'slide' | 'pdf'): Promise<void> {
  if (!pages.length) return;
  const frame = element('iframe', 'office-print-frame');
  frame.tabIndex = -1;
  frame.setAttribute('aria-hidden', 'true');
  document.body.append(frame);
  const target = frame.contentDocument;
  const window = frame.contentWindow;
  if (!target || !window) { frame.remove(); throw new Error('Print view unavailable') }
  target.title = name;
  const word = format === 'word' || format === 'slide';
  const styles = word ? [...document.querySelectorAll<HTMLLinkElement>('link[rel="stylesheet"]')]
    .filter(link => /\/(theme|workbench|panels|katex\.min)\.css$/u.test(new URL(link.href).pathname))
    .map(link => new Promise<void>((resolve, reject) => {
      const copy = target.createElement('link');
      copy.rel = 'stylesheet';
      copy.href = link.href;
      copy.addEventListener('load', () => resolve(), { once: true });
      copy.addEventListener('error', () => reject(new Error('Print stylesheet unavailable')), { once: true });
      target.head.append(copy);
    })) : [];
  if (word) {
    target.documentElement.dataset.theme = 'light';
    target.body.className = 'word-print-output';
  }
  for (const face of fonts) target.fonts.add(face);
  const stylesheet = target.createElement('style');
  // A fractional PDF page rounded down here can overflow onto a blank sheet.
  stylesheet.textContent = (word ? wordPrintCss : printableCss) + mountPrintPages(target.body, pages, word || format === 'pdf', format === 'slide');
  target.head.append(stylesheet);
  const dispose = () => frame.remove();
  window.addEventListener('afterprint', dispose, { once: true });
  try {
    await Promise.all(styles);
    await Promise.allSettled([...target.images].map(image => image.decode()));
    await target.fonts.ready;
    window.focus();
    window.print();
  } catch (error) { dispose(); throw error }
}

export function officeArchive(entries: Record<string, Uint8Array>): Uint8Array {
  return zipSync(entries, { level: 0 });
}
