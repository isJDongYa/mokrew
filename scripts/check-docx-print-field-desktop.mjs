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
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createCanvas } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs';
import { editText, printFieldFixtures, printInstructions, visibleProse } from './docx-print-field-cases.mjs';

export { printFieldFixtures };

async function inspectPrintedPage(bytes) {
  const loading = getDocument({ data: new Uint8Array(bytes), verbosity: 0, isEvalSupported: false });
  try {
    const document = await loading.promise;
    assert.equal(document.numPages, 1);
    const page = await document.getPage(1);
    const viewport = page.getViewport({ scale: 2 });
    const canvas = createCanvas(viewport.width, viewport.height);
    const canvasContext = canvas.getContext('2d');
    await page.render({ canvas, canvasContext, viewport }).promise;
    const text = (await page.getTextContent()).items.map(item => item.str ?? '').join(' ').replace(/\s+/gu, ' ').trim();
    const pixels = Buffer.from(canvasContext.getImageData(0, 0, canvas.width, canvas.height).data);
    return { dimensions: [canvas.width, canvas.height], text, pixels };
  } finally {
    await loading.destroy();
  }
}

export async function checkDocxPrintFields({ openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, hit, click,
  valueOf, waitForForm, toggleMax, resize, project, savedChecklistSamples, ui, readable, passed }) {
  const page = '.document-body .office-page[data-document-page="1"]';
  const editedProse = [visibleProse[0], editText, ...visibleProse.slice(1)];
  const rows = page + ' p[data-paragraph]';
  const inspect = '.office-inspection-dialog[open]';
  const paper = '.word-print-preview[open]';
  const button = label => 'button[aria-label=' + JSON.stringify(label) + ']';
  const menu = label => '[role=menuitem][aria-label=' + JSON.stringify(label) + ']';
  const blocks = output => (Buffer.from(output['word/document.xml']).toString().match(/<w:p(?: [^>]+)?>[\s\S]*?<\/w:p>/gu) ?? [])
    .filter(block => /Output station|Paper route|Archive control/u.test(block));
  const screen = () => evaluate('(() => {const page = ' + ui(page) + '; if (!page) return [];'
    + 'const origin = page.getBoundingClientRect(); return Array.from(document.querySelectorAll(' + JSON.stringify(rows) + '), item => {'
    + 'const {x,y,height,width} = item.getBoundingClientRect();'
    + 'return [item.innerText.trim(), (x-origin.x), (y-origin.y), height, width]}); })()');
  const visible = expected => until(async () => JSON.stringify((await screen()).map(([text]) => text)) === JSON.stringify(expected),
    'paint only the authored prose in the native word reader');

  async function openInspection(expected) {
    await hit('show native Word file commands', '.office-file-menu');
    try {
      await hit('open document inspection', menu('检查文档'));
    } catch (error) {
      const commands = await evaluate('Array.from(document.querySelectorAll("[role=menuitem]"), item => item.getAttribute("aria-label"))');
      throw new Error('Word inspection command was unavailable: ' + commands.join(', '), { cause: error });
    }
    const cards = inspect + ' [data-word-inspection-kind="print-field"]';
    if (expected.length) {
      await until(() => evaluate('document.querySelectorAll(' + JSON.stringify(cards) + ').length === ' + expected.length),
        'inspect each stored printing directive');
      assert.deepEqual(await evaluate('Array.from(document.querySelectorAll(' + JSON.stringify(cards) + '), card => ['
        + 'card.querySelector("pre").textContent, card.querySelector("small:last-child")?.textContent ?? ""])'),
      expected.map(({ code, raw, operands }) => {
        const rectangles = (operands ?? []).filter(operand => operand.kind === 'postscript').map(operand => operand.rectangle);
        return [code ?? raw, rectangles.length ? '绘图区域 · ' + rectangles.join(' → ') : ''];
      }));
      assert.equal(await evaluate('document.querySelectorAll(' + JSON.stringify(cards + ' pre > *') + ').length'), 0);
      await shot('docx-101-print-field-source');
    } else {
      await until(() => evaluate(ui(inspect + ' [role=status]') + '?.textContent.startsWith("0 条批注")'), 'generic inspection completes');
      assert.equal(await evaluate('document.querySelectorAll(' + JSON.stringify(cards) + ').length'), 0);
    }
    await hit('close document inspection', inspect + ' ' + button('关闭'));
  }

  async function openEdit() {
    const ribbon = '.document-ribbon:not([hidden])';
    if (!await evaluate('Boolean(' + ui(ribbon) + ')')) {
      await hit('show the Word editing ribbon', button('编辑') + '.document-mode');
    }
    await until(() => evaluate('Boolean(' + ui(ribbon) + ')'), 'show the active Word editing ribbon');
  }

  async function ordinaryEdit(name) {
    const initial = unzipSync(readFileSync(join(project, name)));
    await openEdit();
    await hit('show insertion commands', '[role=tab][aria-label="插入"]');
    await hit('insert native Word paragraph', '.document-ribbon ' + button('插入段落'));
    const input = '.form-popover textarea';
    await until(() => evaluate('Boolean(' + ui(input) + ')'), 'edit the Word narrative before printing');
    await valueOf(input, editText);
    await click('.form-popover form button[type=submit]');
    await waitForForm();
    await saveDocument();
    const bytes = readFileSync(join(project, name));
    const saved = unzipSync(bytes);
    assert.deepEqual(blocks(saved), blocks(initial));
    assert.ok(Buffer.from(saved['word/document.xml']).toString().includes(editText));
    if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, name), bytes);
    await reopenSavedOffice(name, page);
    await visible(editedProse);
  }

  async function exportOrdinaryPDF(output) {
    await hit('open ordinary Word print preview', '.document-reading-controls:not([hidden]) ' + button('打印预览'));
    const printPage = paper + ' .word-print-sheets .word-print-paper';
    await until(() => evaluate(ui(printPage) + '?.innerText.includes(' + JSON.stringify(editText) + ')'), 'paint the actual print preview');
    const printText = await evaluate(ui(printPage) + '.innerText');
    for (const paragraph of [...visibleProse, editText]) assert.ok(printText.includes(paragraph), paragraph);
    assert.doesNotMatch(printText, /proof-page|stale-|profile|nested source cache/u);
    await evaluate('window.__wordPrintFieldPDF = null');
    await hit('create the regular PDF', paper + ' [data-word-print-export-pdf]:not(:disabled)');
    await until(() => evaluate('typeof window.__wordPrintFieldPDF === "string"'), 'receive the actual print PDF');
    const bytes = Buffer.from(await evaluate('window.__wordPrintFieldPDF'), 'base64');
    assert.match(bytes.subarray(0, 8).toString(), /^%PDF-/u);
    if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, output), bytes);
    await hit('close the print preview', paper + ' ' + button('关闭'));
    return bytes;
  }

  await resize(1640, 980);
  if (savedChecklistSamples) mkdirSync(savedChecklistSamples, { recursive: true });
  await evaluate('(() => { const original = URL.createObjectURL; const click = HTMLAnchorElement.prototype.click;'
    + 'const blobs = new Map(); URL.createObjectURL = function(blob) { const url = original.call(this, blob);'
    + 'if (blob.type === "application/pdf") blobs.set(url, blob); return url; };'
    + 'HTMLAnchorElement.prototype.click = function() { const blob = blobs.get(this.href);'
    + 'if (!this.download || !blob) return click.call(this); blobs.delete(this.href);'
    + 'const reader = new FileReader(); reader.onload = () => { window.__wordPrintFieldPDF = String(reader.result).split(",", 2)[1]; };'
    + 'reader.readAsDataURL(blob); }; })()');
  const [withFields, ordinary] = printFieldFixtures;
  await openOffice(withFields, page);
  await visible(visibleProse);
  await ordinaryEdit(withFields);
  const withFieldsGeometry = await screen();
  await openEdit();
  await openInspection(printInstructions);
  await readable('ready the Word print toolbar');
  const withFieldsPDF = await exportOrdinaryPDF('docx-101-printer-directives-export.pdf');
  await toggleMax(false);
  await openOffice(ordinary, page);
  await visible(visibleProse);
  await ordinaryEdit(ordinary);
  const ordinaryGeometry = await screen();
  assert.deepEqual(ordinaryGeometry, withFieldsGeometry);
  await openEdit();
  await openInspection([]);
  await readable('ready the ordinary Word print toolbar');
  const ordinaryPDF = await exportOrdinaryPDF('docx-101-ordinary-layout-export.pdf');
  const [withFieldsPage, ordinaryPage] = await Promise.all([inspectPrintedPage(withFieldsPDF), inspectPrintedPage(ordinaryPDF)]);
  assert.deepEqual(withFieldsPage.dimensions, ordinaryPage.dimensions);
  assert.equal(withFieldsPage.text, ordinaryPage.text);
  assert.doesNotMatch(withFieldsPage.text, /proof-page|stale-|profile|nested source cache/u);
  assert.ok(withFieldsPage.pixels.equals(ordinaryPage.pixels), 'PRINT directives leave the exported page pixel-identical');
  await toggleMax(false);
  await resize(1280, 900);
  passed('DOCX-V066');
}
