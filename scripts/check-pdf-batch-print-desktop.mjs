import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { copyFileSync, existsSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const first = 'pdf-59-canal-print-range-and-paper.pdf';
const second = 'pdf-77-calibrated-rectilinear-measurement.pdf';
export const pdfBatchPrintFixtures = [first, second];
const dialog = 'dialog.pdf-print-preview[open]';
const picker = 'dialog.path-picker[open]';
const button = label => `button[aria-label=${JSON.stringify(label)}]`;

function assertPixel(actual, expected) {
  assert.ok(actual.length >= 3 && expected.every((value, index) => Math.abs(value - actual[index]) < 10),
    `Expected RGB ${expected}, saw ${actual}`);
}

function independentRaster(file, page, x, y) {
  const image = execFileSync('pdftoppm', ['-cropbox', '-r', '72', '-f', String(page), '-l', String(page), '-singlefile', file],
    { maxBuffer: 8 * 1024 * 1024 });
  const typeEnd = image.indexOf(10);
  const boundsEnd = image.indexOf(10, typeEnd + 1);
  const depthEnd = image.indexOf(10, boundsEnd + 1);
  assert.equal(image.subarray(0, typeEnd).toString(), 'P6');
  assert.equal(image.subarray(boundsEnd + 1, depthEnd).toString(), '255');
  const [width, height] = image.subarray(typeEnd + 1, boundsEnd).toString().split(' ').map(Number);
  const offset = depthEnd + 1 + (Math.floor(y * height) * width + Math.floor(x * width)) * 3;
  return [...image.subarray(offset, offset + 3)];
}

export async function checkPdfBatchPrintDesktop(context) {
  const { call, evaluate, hit, openOffice, passed, project, resize, savedChecklistSamples, shot, ui, until, valueOf } = context;
  const original = new Map(pdfBatchPrintFixtures.map(name => [name, readFileSync(join(project, name))]));
  const sheets = dialog + ' [data-pdf-print-job-page]';
  const queue = dialog + ' .pdf-print-queue';
  const toolbar = label => hit(label, dialog + ' .panel-toolbar ' + button(label) + ':not(:disabled)');
  const ready = count => until(() => evaluate(`(() => {
    const sheets = document.querySelectorAll(${JSON.stringify(sheets)});
    return sheets.length === ${count} && [ ...sheets ].every(sheet => {
      const image = sheet.querySelector('img'); return image?.complete && image.naturalWidth > 0;
    }) && !${ui(dialog + ' ' + button('打印'))}?.disabled;
  })()`), `preview paints all ${count} chosen pages`);
  const sequence = () => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(sheets)}), sheet => [
    sheet.dataset.pdfPrintJobPage, sheet.dataset.pdfPrintSourceName, sheet.dataset.pdfPrintPage,
  ])`);
  const changeRange = async range => {
    await valueOf(dialog + ' input[aria-label="打印页码范围"]', range);
    await toolbar('应用打印范围和设置');
  };
  const previewPixel = (jobPage, x, y) => evaluate(`(() => {
    const image = ${ui(dialog + ` [data-pdf-print-job-page="${jobPage}"] img`)};
    const canvas = document.createElement('canvas'); canvas.width=image.naturalWidth; canvas.height=image.naturalHeight;
    const ctx = canvas.getContext('2d'); ctx.drawImage(image, 0, 0);
    return [...ctx.getImageData(Math.floor(canvas.width * ${x}), Math.floor(canvas.height * ${y}), 1, 1).data];
  })()`);

  await resize(1480, 980);
  await openOffice(first, 'canvas.pdf-page');
  await hit('open the main PDF print preview', '.document-reading-controls:not([hidden]) ' + button('打印预览'));
  await ready(3);
  await toolbar('添加打印文件…');
  await hit('choose the second existing PDF', picker + ` .path-picker-row[data-path=${JSON.stringify(join(project, second))}]`);
  await hit('add the chosen PDF to the print queue', picker + ' ' + button('确认') + ':not(:disabled)');
  await ready(5);
  assert.deepEqual(await sequence(), [['1',first,'1'],['2',first,'2'],['3',first,'3'],['4',second,'1'],['5',second,'2']]);
  await changeRange('2');
  await ready(3);
  await hit('select the other file range', queue + ' ' + button(second));
  await changeRange('2');
  await ready(2);
  assert.deepEqual(await sequence(), [['1',first,'2'],['2',second,'2']]);
  await hit('move the second input PDF before the first', queue + ' ' + button('前移 · ' + second));
  await ready(2);
  assert.deepEqual(await sequence(), [['1',second,'2'],['2',first,'2']]);
  const groups = dialog + ' .pdf-print-source-heading';
  assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(groups)}), heading => [
    heading.dataset.pdfPrintSource, heading.querySelector('.muted').textContent,
  ])`), [[second,'2'],[first,'2']]);
  const witnesses = [[second, .05, .05, [25,51,92]], [first, .76, .72, [255,0,255]]];
  for (const [index, [file,x,y,expected]] of witnesses.entries()) {
    assertPixel(independentRaster(join(project, file), 2, x, y), expected);
    assertPixel(await previewPixel(index + 1, x, y), expected);
  }
  await shot('checklist-pdf-batch-source-order');

  const downloads = join(project, 'batch-print-output');
  mkdirSync(downloads, { recursive:true });
  await call('Page.setDownloadBehavior', { behavior:'allow', downloadPath:downloads });
  await toolbar('导出打印版 PDF');
  const exported = join(downloads, '批量打印-print.pdf');
  await until(() => existsSync(exported), 'download the reordered PDF print job', 30000);
  const info = execFileSync('pdfinfo', ['-f','1','-l','2','-box',exported], { encoding:'utf8' });
  assert.match(info, /^Pages:\s+2$/m);
  const boxes = [...info.matchAll(/^Page\s+\d+ size:\s+([\d.]+) x ([\d.]+) pts/gm)].map(row => row.slice(1,3).map(Number));
  assert.deepEqual(boxes.map(size => size.map(Math.round)), [[612,792],[540,320]]);
  for (const [index, [,x,y,expected]] of witnesses.entries()) assertPixel(independentRaster(exported, index + 1, x, y), expected);
  await call('Page.setDownloadBehavior', { behavior:'default' });
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive:true });
    copyFileSync(exported, join(savedChecklistSamples, 'batch-77-59-reordered-print-output.pdf'));
  }
  await toolbar('关闭');
  for (const [file, bytes] of original) assert.deepEqual(readFileSync(join(project, file)), bytes);
  passed('PDF-R085','PDF-E262');
}
