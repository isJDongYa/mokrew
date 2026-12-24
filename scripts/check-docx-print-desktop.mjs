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
import { unzipSync } from 'fflate';

export const printFixtures = ['docx-63-rivergate-print-dispatch.docx'];

export async function checkDocxPrint({ openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
  hit, click, valueOf, toggleMax, resize, waitForForm, project, savedChecklistSamples, ui, host, workspace }) {
  const [name] = printFixtures;
  const pages = '.document-body .office-page';
  const paper = '.word-print-preview[open]';
  const sheets = paper + ' .word-print-sheets';
  const physical = sheets + ' > .word-print-sheet > .word-print-paper';
  const element = attribute => paper + ' [data-word-print-' + attribute + ']';
  const button = label => 'button[aria-label=' + JSON.stringify(label) + ']';
  const format = label => '[role=tab][aria-label=' + JSON.stringify(label) + ']';
  const input = '.form-popover textarea';
  const source = join(project, name);
  const newParagraph = 'Verified print dispatch by Mateo Shaw.';
  const background = 'word/media/print-ledger.png';
  const originalZip = unzipSync(readFileSync(source));

  async function readSides() {
    return await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(physical)}), node => ({
      dimensions: [parseFloat(node.style.inlineSize), parseFloat(node.style.blockSize)],
      label: node.dataset.wordPrintLabel,
      pages: node.dataset.wordPrintOutputSide
        ? Array.from(node.querySelectorAll(':scope > [data-word-print-source]'), slot => Number(slot.dataset.wordPrintSource) || null)
        : [Number(node.dataset.wordPrintPage)],
    }))`);
  }
  async function proofSides(indices) {
    await until(async () => JSON.stringify((await readSides()).map(side => side.pages)) === JSON.stringify(indices), 'show the expected physical paper order');
  }
  async function exportBytes(attribute) {
    await evaluate('window.__wordDownloads.length = 0');
    await hit('start Word export ' + attribute, element(attribute) + ':not(:disabled)');
    try {
      await until(() => evaluate('window.__wordDownloads.length === 1'), 'finish the requested native print download');
    } catch (error) {
      throw new Error('Word print output ' + attribute + ' did not download. ' + await evaluate(`({
        count: window.__wordDownloads?.length, notice: window.__wordPrintNotices,
        status: document.querySelector('.word-print-status')?.innerText,
      })`).then(JSON.stringify), { cause: error });
    }
    const item = await evaluate('window.__wordDownloads[0]');
    const bytes = Buffer.from(item.base64, 'base64');
    assert.ok(bytes.length > 1024);
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples, { recursive: true });
      writeFileSync(join(savedChecklistSamples, item.name), bytes);
    }
    return { name: item.name, bytes };
  }

  await resize(1600, 1000);
  await openOffice(name, pages);
  await hit('open the native Word editor', button('编辑') + '.document-mode');
  await hit('display Insert tools', format('插入'));
  await hit('select the native paragraph editor', '.document-ribbon ' + button('插入段落'));
  await until(() => evaluate('Boolean(' + ui(input) + ')'), 'edit the native body text before printing');
  await valueOf(input, newParagraph);
  await click('.form-popover form button[type=submit]');
  await waitForForm();
  await saveDocument();
  const saved = unzipSync(readFileSync(source));
  assert.deepEqual(saved[background], originalZip[background]);
  assert.ok(Buffer.from(saved['word/document.xml']).toString().includes(newParagraph));
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, name), readFileSync(source));
  await reopenSavedOffice(name, pages);

  const reading = '.document-reading-controls:not([hidden])';
  const readerPages = await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(pages)}), node => ({
    dimensions: [parseFloat(node.style.inlineSize), parseFloat(node.style.minBlockSize)],
    label: node.dataset.pageLabel,
  }))`);
  await valueOf(reading + ' .page-controls input[type=number]', '3');
  await hit('show the actual Word print preview', reading + ' ' + button('打印预览'));
  await proofSides([[1], [2], [3], [4]]);
  const first = await readSides();
  assert.deepEqual(first.map(({ dimensions, label }) => ({ dimensions, label })), readerPages);
  passed('DOCX-R070');
  assert.ok(first[0].dimensions[0] < first[0].dimensions[1]);
  assert.ok(first[2].dimensions[0] > first[2].dimensions[1]);
  assert.equal(await evaluate('Boolean(' + ui(sheets + ' .word-page-background-image') + ')'), false);

  const printer = element('device');
  assert.match(await evaluate(ui(printer) + '.selectedOptions[0]?.textContent'), /系统/gu);
  assert.ok(Array.isArray(await evaluate('window.mokrew.wordPrinters()')));
  await valueOf(element('copies'), '3');
  await evaluate(ui(element('copies')) + '.dispatchEvent(new Event("input", {bubbles:true}))');
  assert.equal(await evaluate(ui(element('option="collate"')) + '?.disabled'), false);
  await valueOf(element('duplex'), 'longEdge');
  assert.equal(await evaluate(ui(element('duplex')) + '?.value'), 'longEdge');

  await valueOf(element('scope'), 'current');
  await proofSides([[3]]);
  passed('DOCX-E285');

  await valueOf(element('scope'), 'range');
  await evaluate(`(() => {
    const field = ${ui(element('range'))};
    field.value = '1,3-4';
    field.dispatchEvent(new Event('input', {bubbles:true}));
  })()`);
  await proofSides([[1], [3], [4]]);
  passed('DOCX-E277', 'DOCX-R066');

  await click(element('option="reverse"'));
  await proofSides([[4], [3], [1]]);
  passed('DOCX-E281');

  await valueOf(element('layout'), 'two');
  await proofSides([[4, 3], [1, null]]);
  await valueOf(element('layout'), 'four');
  await proofSides([[4, 3, 1, null]]);
  passed('DOCX-E282', 'DOCX-R069');

  await valueOf(element('layout'), 'single');
  await click(element('option="reverse"'));
  await proofSides([[1], [3], [4]]);
  await click(element('option="comments"'));
  await until(() => evaluate('Boolean(' + ui(sheets + ' [data-word-print-comment]') + ')'), 'display a real native Word comment in the printed margin');
  const revisions = element('option="revisions"');
  if (!await evaluate(ui(revisions) + '.checked')) await click(revisions);
  await until(() => evaluate('Boolean(' + ui(sheets + ' [data-word-revision-visible="true"]') + ')'), 'show tracked native changes on the paper');
  passed('DOCX-E284', 'DOCX-R067');

  await click(element('option="background"'));
  await until(() => evaluate(ui(sheets + ' .word-page-background-image') + '?.style.backgroundImage.startsWith("url(") === true'), 'paint the native page image on the selected papers');
  passed('DOCX-E283', 'DOCX-R068');
  await shot('docx-40-word-print-paper-controls');

  await evaluate(`(() => {
    window.__wordDownloads = [];
    window.__wordPrintNotices = [];
    const notice = document.querySelector('#notice');
    new MutationObserver(() => { if (notice.textContent) window.__wordPrintNotices.push(notice.textContent); })
      .observe(notice, { childList: true, subtree: true, characterData: true });
    const create = URL.createObjectURL;
    const click = HTMLAnchorElement.prototype.click;
    const outputs = new Map();
    URL.createObjectURL = function(blob) {
      const url = create.call(this, blob);
      if (['application/pdf', 'application/zip', 'image/png'].includes(blob.type)) outputs.set(url, blob);
      return url;
    };
    HTMLAnchorElement.prototype.click = function() {
      const blob = outputs.get(this.href);
      if (!blob || !this.download) return click.call(this);
      const filename = this.download;
      outputs.delete(this.href);
      const reader = new FileReader();
      reader.onload = () => window.__wordDownloads.push({name: filename, base64: String(reader.result).split(',', 2)[1]});
      reader.readAsDataURL(blob);
    };
  })()`);
  const pdf = await exportBytes('export-pdf');
  assert.match(pdf.bytes.subarray(0, 8).toString(), /^%PDF-/u);
  assert.ok(pdf.name.endsWith('.pdf'));
  const pdfPath = join(project, pdf.name);
  writeFileSync(pdfPath, pdf.bytes);
  const { id: pdfId } = await host.runtime.dispatch('document.open', { workspace: workspace.id, path: pdfPath });
  const selectedPapers = await readSides();
  const result = await host.runtime.dispatch('document.preview', { id: pdfId, page: 1 });
  assert.equal(result.content.pageCount, selectedPapers.length);
  assert.deepEqual(result.content.pageLabels.map(page => page.label), selectedPapers.map(page => page.label));
  for (const [index, paper] of selectedPapers.entries()) {
    const snapshot = await host.runtime.dispatch('document.preview', { id: pdfId, page: index + 1 });
    assert.deepEqual(snapshot.content.pages[0].mediaBox.slice(2).map(Math.round), paper.dimensions.map(size => Math.round(size * .75)));
  }
  await host.runtime.dispatch('document.discard', { id: pdfId });
  passed('DOCX-E286', 'DOCX-R071', 'DOCX-V114');

  const pngs = await exportBytes('export-images');
  assert.ok(pngs.name.endsWith('.zip'));
  const images = Object.values(unzipSync(pngs.bytes));
  assert.equal(images.length, 3);
  for (const [index, file] of images.entries()) {
    const png = Buffer.from(file);
    assert.equal(png.subarray(1, 4).toString(), 'PNG');
    const width = png.readUInt32BE(16), height = png.readUInt32BE(20);
    assert.ok(index === 0 ? width < height : width > height);
  }
  passed('DOCX-E287');
  await hit('close Word print preview', paper + ' ' + button('关闭'));
  await toggleMax(false);
  await resize(1280, 900);
}
