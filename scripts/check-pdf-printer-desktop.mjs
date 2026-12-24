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
import { execFileSync } from 'node:child_process';
import { copyFileSync, existsSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const fixture = 'pdf-59-canal-print-range-and-paper.pdf';
export const pdfPrinterFixtures = [fixture];
const dialog = 'dialog.pdf-print-preview[open]';
const chooser = dialog + ' select[aria-label="打印机"]';
const btn = label => dialog + ` button[aria-label=${JSON.stringify(label)}]:not(:disabled)`;

export async function checkPdfPrinterDesktop(context) {
  const { evaluate, hit, openOffice, passed, project, resize, savedChecklistSamples, shot, ui, until, valueOf } = context;
  const spool = process.env.MOKREW_PDF_PRINT_SPOOL;
  assert.ok(spool && process.env.CUPS_SERVER?.startsWith('127.0.0.1:'), 'must use the isolated loopback IPP registry');
  const devices = await evaluate('window.mokrew.wordPrinters()');
  assert.deepEqual(devices, [
    { name:'mokrew_virtual_alpha', displayName:'mokrew virtual Alpha' },
    { name:'mokrew_virtual_bravo', displayName:'mokrew virtual Bravo' },
  ]);
  const original = readFileSync(join(project, fixture));
  await resize(1480, 950);
  await openOffice(fixture, 'canvas.pdf-page');
  await hit('open PDF print preview', '.document-reading-controls:not([hidden]) button[aria-label="打印预览"]');
  await until(() => evaluate(`${ui(chooser)}?.options.length===3`), 'the two virtual system devices and the print dialog are offered');
  assert.deepEqual(await evaluate(`Array.from(${ui(chooser)}.options, option => [option.value, option.text])`), [
    ['','系统打印对话框'], ['mokrew_virtual_alpha','mokrew virtual Alpha'], ['mokrew_virtual_bravo','mokrew virtual Bravo'],
  ]);
  assert.equal(await evaluate(ui(chooser)+'.value'), '');
  await valueOf(dialog + ' input[aria-label="打印页码范围"]', '2');
  await hit('print only PDF page two', btn('应用打印范围和设置'));
  await until(() => evaluate(`Boolean(${ui(btn('打印'))}) && ${ui(dialog+' [data-pdf-print-page="2"] img')}?.complete`), 'paint the chosen page before printing');
  await valueOf(chooser, 'mokrew_virtual_bravo');
  assert.equal(await evaluate(ui(chooser)+'.value'), 'mokrew_virtual_bravo');
  await shot('checklist-pdf-choose-virtual-printer');
  await hit('print to the selected isolated Bravo queue', btn('打印'));
  const alpha = join(spool, 'mokrew_virtual_alpha.pdf');
  const bravo = join(spool, 'mokrew_virtual_bravo.pdf');
  await until(() => existsSync(bravo), 'second virtual printer receives native PDF print bytes', 25000);
  assert.equal(existsSync(alpha), false, 'the first queue did not receive the job');
  await until(() => evaluate(`!${ui('.pdf-print-export')} && Boolean(${ui(btn('打印'))})`), 'native printing completed and cleared its rendering surface');
  const python = process.env.MOKREW_PDF_PYTHON;
  if (python) {
    const pageCount = execFileSync(python, ['-c',
      'from pypdf import PdfReader; import sys; print(len(PdfReader(sys.argv[1], strict=True).pages))', bravo],
    { encoding:'utf8' });
    assert.equal(Number(pageCount.trim()), 1);
  } else {
    assert.match(execFileSync('pdfinfo', [bravo], { encoding:'utf8' }), /^Pages:\s+1$/m);
  }
  const raster = execFileSync('pdftoppm', ['-r','72','-singlefile',bravo], { maxBuffer: 8 * 1024 * 1024 });
  const data = raster.indexOf(10, raster.indexOf(10, raster.indexOf(10) + 1) + 1) + 1;
  let painted = 0;
  for (let offset = data; offset < raster.length; offset += 3) {
    if (raster[offset] > 245 && raster[offset + 1] < 12 && raster[offset + 2] > 245) painted += 1;
  }
  assert.ok(painted > 100, 'Poppler finds the native magenta annotation painted on the spooled page');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive:true });
    copyFileSync(bravo, join(savedChecklistSamples, 'pdf-59-virtual-printer-bravo.pdf'));
  }
  await hit('close the native PDF print preview', btn('关闭'));
  assert.deepEqual(readFileSync(join(project, fixture)), original);
  passed('PDF-E257');
}
