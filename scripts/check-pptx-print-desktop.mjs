import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { copyFileSync, existsSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const name = 'pptx-42-notes-and-handout-masters.pptx';
export const pptxPrintFixtures = [name];
const modal = '.office-slide-print-preview[open]';
const paper = modal + ' .office-slide-print-paper';
const control = (tag, label) => modal + ' ' + tag + '[aria-label=' + JSON.stringify(label) + ']';
const layout = control('select', '打印内容'), color = control('select', '打印颜色');
const range = control('input', '选择要打印的幻灯片'), hidden = control('input', '打印隐藏幻灯片');
const display = control('select', '纸面查看方式');

export async function checkPptxPrintDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, ui, valueOf, resize, shot,
    call, host, tree, project, savedChecklistSamples, passed } = context;
  const sheets = filters => `Array.from(document.querySelectorAll(${JSON.stringify(paper + filters)}))`;
  const count = (value, filters = '') => until(() => evaluate(`${sheets(filters)}.length === ${value}`), 'physical print page count ' + value);
  const printOpen = () => hit('open PPTX print preview', '.document-reading-controls button[aria-label="打印预览"]');
  const close = () => hit('close PPTX print preview', control('button', '关闭'));
  const openFileMenu = () => hit('open presentation file menu', '.document-ribbon:not([hidden]) .office-file-menu');
  const enterEdit = () => hit('enter desktop PPTX editing', 'button.document-mode[aria-label="编辑"]');
  const path = join(project, name);
  const untouched = unzipSync(readFileSync(path));
  const pdfModule = join(tree, 'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/document/pdfDocumentModel.js');
  const { parsePdfDocumentModel } = await import(pathToFileURL(pdfModule));

  await resize(1536, 968);
  await openOffice(name, '.slide-surface[data-document-page="1"]');
  await printOpen();
  await count(2, '[data-slide-print-layout="handout"]:not([hidden])');
  const sourceSlides = await evaluate(`${sheets('')}.map(p => [...p.querySelectorAll('[data-print-source-slide]')].map(node => Number(node.dataset.printSourceSlide)))`);
  assert.deepEqual(sourceSlides, [[1, 2, 3], [5, 6]]);
  await shot('checklist-pptx-42-handout-print-continuous');
  await valueOf(display, 'single');
  await count(1, ':not([hidden])');
  await hit('turn to the second physical handout paper', control('button', '下一张纸') + ':not(:disabled)');
  assert.equal(await evaluate(`${ui(paper + ':not([hidden])')}?.dataset.slidePrintPaper`), '2');
  await shot('checklist-pptx-42-handout-print-second-paper');
  await valueOf(display, 'continuous');
  const handoutDirectory = join(project, 'handout-pdf');
  mkdirSync(handoutDirectory);
  const handoutPath = join(handoutDirectory, name.replace(/\.pptx$/u, '.pdf'));
  const handoutGeometry = await evaluate(`${sheets('')}.map(paper => {
    const bounds = paper.getBoundingClientRect();
    return [...paper.querySelectorAll('[data-print-source-slide]')].map(slide => {
      const region = slide.getBoundingClientRect();
      return { slide: Number(slide.dataset.printSourceSlide),
        left: (region.left - bounds.left) / bounds.width, top: (region.top - bounds.top) / bounds.height,
        right: (region.right - bounds.left) / bounds.width, bottom: (region.bottom - bounds.top) / bounds.height };
    });
  })`);
  await call('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: handoutDirectory });
  try {
    await hit('export the same three-up handout shown in the paper preview', control('button', '导出 PDF'));
    await until(() => existsSync(handoutPath), 'save the rendered two-page handout PDF', 30_000);
  } finally { await call('Page.setDownloadBehavior', { behavior: 'default' }) }
  const witness = { 1: 'Layout color mapping', 2: 'Local placeholder position', 3: 'Master strip hidden',
    5: 'Local background', 6: 'Master paper fallback' };
  const pdfGeometry = JSON.parse(execFileSync('swift', ['-e', `
import Foundation
import PDFKit
let pdf = PDFDocument(url: URL(fileURLWithPath: CommandLine.arguments[1]))!
let queries = CommandLine.arguments.dropFirst(2)
let positions = queries.flatMap { query in
  pdf.findString(query, withOptions: []).flatMap { hit in
    hit.pages.map { page -> [String: Any] in
      let paper = page.bounds(for: .mediaBox)
      let rect = hit.bounds(for: page)
      return ["query": query, "page": pdf.index(for: page),
        "left": (rect.minX-paper.minX)/paper.width, "top": (paper.maxY-rect.maxY)/paper.height,
        "right": (rect.maxX-paper.minX)/paper.width, "bottom": (paper.maxY-rect.minY)/paper.height]
    }
  }
}
let encoded = try JSONSerialization.data(withJSONObject: ["pages": pdf.pageCount, "positions": positions])
print(String(decoding: encoded, as: UTF8.self))
`, handoutPath, ...Object.values(witness), 'Sunset palette'], { encoding: 'utf8' }));
  assert.equal(pdfGeometry.pages, 2);
  for (const [page, regions] of handoutGeometry.entries()) for (const region of regions) {
    assert.ok(pdfGeometry.positions.some(position => position.page === page && position.query === witness[region.slide]
        && position.left >= region.left - .014 && position.top >= region.top - .014
        && position.right <= region.right + .014 && position.bottom <= region.bottom + .014),
      'PDF places native slide ' + region.slide + ' in the same preview slot ' + JSON.stringify({ region, pdfGeometry }));
  }
  assert.ok(!pdfGeometry.positions.some(position => position.query === 'Sunset palette'));
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(handoutPath, join(savedChecklistSamples, 'pptx-42-handout-preview-matched.pdf'));
  }
  await valueOf(layout, 'notes');
  await count(5, '[data-slide-print-layout="notes"]:not([hidden])');
  const notesText = () => evaluate(`${ui(paper + '[data-slide-print-layout="notes"]')}?.textContent`);
  assert.match(await notesText(), /Slide 1 briefing notes/u);
  assert.match(await notesText(), /Layout color mapping/u);
  await valueOf(layout, 'outline');
  await count(5, '[data-slide-print-layout="outline"]:not([hidden])');
  assert.match(await evaluate(`${ui(paper)}?.textContent`), /Layout color mapping.*Confirm the incoming shift/su);
  await valueOf(layout, 'notes');
  await valueOf(color, 'gray');
  await until(() => evaluate(`getComputedStyle(${ui(paper)}).filter === 'grayscale(1)'`), 'grayscale notes paper');
  await shot('checklist-pptx-42-gray-notes-print');
  await valueOf(color, 'bw');
  await until(() => evaluate(`getComputedStyle(${ui(paper)}).filter === 'grayscale(1) contrast(2)'`), 'black and white output choice');
  await valueOf(color, 'clr');
  await valueOf(range, '6-2');
  await count(0);
  await until(() => evaluate(`${ui(range)}.getAttribute('aria-invalid') === 'true'`), 'invalid page range narrows no output');
  await valueOf(range, '2, 4–5');
  await count(2);
  assert.deepEqual(await evaluate(`${sheets('')}.map(page=>Number(page.dataset.printSourceSlide))`), [2, 5]);
  await hit('include the explicitly selected hidden slide in print', hidden);
  await count(3);
  assert.deepEqual(await evaluate(`${sheets('')}.map(page=>Number(page.dataset.printSourceSlide))`), [2, 4, 5]);

  const downloads = join(project, 'presentation-print-output');
  mkdirSync(downloads);
  const pdfPath = join(downloads, name.replace(/\.pptx$/u, '.pdf'));
  await call('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: downloads });
  try {
    await hit('export the displayed print range to PDF', control('button', '导出 PDF') + ':not(:disabled)');
    await until(() => existsSync(pdfPath), 'presentation print PDF finished downloading', 30_000);
  } finally { await call('Page.setDownloadBehavior', { behavior: 'default' }) }
  const pdf = parsePdfDocumentModel(readFileSync(pdfPath));
  assert.equal(pdf.getPages().length, 3);
  for (const page of pdf.getPages()) {
    const [x, y, right, bottom] = page.mediaBox;
    assert.ok(Math.abs((right - x) - 540) < 1);
    assert.ok(Math.abs((bottom - y) - 720) < 1);
  }
  const printed = await host.runtime.dispatch('document.open', { path: pdfPath });
  const output = (await host.runtime.dispatch('document.preview', { id: printed.id, view: 'text' })).content.pages;
  assert.match(output[0].text, /Local placeholder position/u);
  assert.match(output[1].text, /Sunset palette/u);
  assert.match(output[2].text, /Local background/u);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(pdfPath, join(savedChecklistSamples, 'pptx-42-print-range-2-4-5.pdf'));
  }
  await close();

  await enterEdit();
  await openFileMenu();
  await hit('open print preview from the editing ribbon', '[role=menuitem][aria-label="打印预览"]');
  await count(2, '[data-slide-print-layout="handout"]');
  await valueOf(layout, 'notes');
  await valueOf(color, 'gray');
  await hit('persist printing of hidden slides', hidden);
  await count(6, '[data-slide-print-layout="notes"]');
  await hit('write print preferences to the native AST', control('button', '保存打印设置'));
  await close();
  await saveDocument();
  const saved = unzipSync(readFileSync(path));
  for (const part of Object.keys(untouched)) if (part !== 'ppt/presProps.xml') assert.deepEqual(saved[part], untouched[part], part);
  assert.match(Buffer.from(saved['ppt/presProps.xml']).toString(), /<p:prnPr prnWhat="notes" clrMode="gray" hiddenSlides="1"/u);
  await reopenSavedOffice(name, '.slide-surface[data-document-page="1"]');
  await printOpen();
  await count(6, '[data-slide-print-layout="notes"]');
  assert.equal(await evaluate(`${ui(color)}?.value`), 'gray');
  assert.equal(await evaluate(`${ui(hidden)}?.checked`), true);
  await close();
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(path, join(savedChecklistSamples, 'pptx-42-print-preferences-desktop-reopened.pptx'));
  }
  passed('PPTX-R069', 'PPTX-R070', 'PPTX-R071', 'PPTX-R072', 'PPTX-R073', 'PPTX-R074',
    'PPTX-E344', 'PPTX-E345', 'PPTX-E347', 'PPTX-E348', 'PPTX-V140');
}
