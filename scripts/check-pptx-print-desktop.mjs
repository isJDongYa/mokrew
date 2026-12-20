import { finishedOutput } from './print-download.mjs';
import assert from 'node:assert/strict';
import { execFile, execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { copyFileSync, existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { promisify } from 'node:util';
import { unzipSync } from 'fflate';
import { applyLiveWorkbenchTheme } from './check-pptx-visual-theme-desktop.mjs';

const name = 'pptx-42-notes-and-handout-masters.pptx';
export const pptxPrintFixtures = [name];
const reviewDeck = 'pptx-52-native-review-anchors.pptx';
export const pptxPrintOptionFixtures = [name, reviewDeck];
const modal = '.office-slide-print-preview[open]';
const paper = modal + ' .office-slide-print-paper';
const control = (tag, label) => modal + ' ' + tag + '[aria-label=' + JSON.stringify(label) + ']';
const layout = control('select', '打印内容'), color = control('select', '打印颜色');
const range = control('input', '选择要打印的幻灯片'), hidden = control('input', '打印隐藏幻灯片');
const display = control('select', '纸面查看方式');
const backgrounds = control('input', '打印幻灯片背景');
const comments = control('input', '打印批注');

export async function checkPptxPrintOptionsDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, openOffice, passed, project, resize, savedChecklistSamples,
    shot, toggleMax, ui, until, valueOf } = context;
  const directory = savedChecklistSamples || join(project, 'print-options');
  mkdirSync(directory, { recursive: true });
  const pdfAction = control('button', '导出 PDF') + ':not(:disabled)';
  const open = async () => {
    await hit('open real presentation print preview', '.document-reading-controls button[aria-label="打印预览"]');
    await until(()=>evaluate(`Boolean(${ui(layout)})`),'mount page settings in print preview');
  };
  const close = () => hit('close presentation print preview', control('button', '关闭'));
  const paperList = () => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(paper)}), sheet => ({
    side: Number(sheet.dataset.slidePrintPaper),
    slide: Number(sheet.dataset.printSourceSlide) || null,
    layout: sheet.dataset.slidePrintLayout || 'slides',
    background: getComputedStyle(sheet).backgroundColor,
    text: sheet.textContent,
    adornments: sheet.querySelectorAll('.office-slide-comment-markers, [data-slide-comment-marker], .slide-search-target, .office-slide-resize-handles, .office-slide-animation-marker').length,
  }))`);
  const revision = id => host.runtime.dispatch('document.status', { id }).then(status => status.revision);
  const outputText = path => JSON.parse(execFileSync('swift', ['-e', `
import Foundation
import PDFKit
let pdf = PDFDocument(url: URL(fileURLWithPath: CommandLine.arguments[1]))!
let pages = (0..<pdf.pageCount).map { pdf.page(at: $0)?.string ?? "" }
print(String(decoding: try JSONEncoder().encode(pages), as: UTF8.self))
`, path], { encoding: 'utf8' }));
  const raster = (path, page) => execFileSync('pdftoppm', ['-f', String(page), '-l', String(page), '-singlefile', '-r', '36', path]);

  async function exportPdf(document, label, count) {
    const download = join(project, 'print-options-' + label);
    mkdirSync(download);
    const path = join(download, document.replace(/\.pptx$/u, '.pdf'));
    await call('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: download });
    try {
      await hit('download the actual ' + label + ' PDF', pdfAction);
      await until(() => finishedOutput(path), 'finish printing ' + label, 30_000);
    } finally { await call('Page.setDownloadBehavior', { behavior: 'default' }) }
    assert.match(execFileSync('pdfinfo', [path], { encoding: 'utf8' }), new RegExp('^Pages:\\s+' + count + '$', 'mu'));
    copyFileSync(path, join(directory, label + '.pdf'));
    return path;
  }

  function pixelsOfColor(image, rgb) {
    const header = /^P6\s+(\d+)\s+(\d+)\s+255\n/u.exec(image.subarray(0, 64).toString('latin1'));
    assert.ok(header, 'read the actual Poppler RGB image');
    const pixels = image.subarray(header[0].length);
    const total = Number(header[1]) * Number(header[2]);
    assert.equal(pixels.length, total * 3);
    let count = 0;
    for (let i = 0; i < pixels.length; i += 3) {
      if (pixels[i] === rgb[0] && pixels[i + 1] === rgb[1] && pixels[i + 2] === rgb[2]) count++;
    }
    return count / total;
  }

  await resize(1536, 968);
  const original = readFileSync(join(project, name));
  await openOffice(name, '.slide-surface[data-document-page="1"]');
  const deckId = await activeDocument();
  const before = await revision(deckId);
  await open();
  await valueOf(layout, 'slides');
  await valueOf(color, 'clr');
  await valueOf(range, '2');
  assert.equal(await evaluate(`${ui(backgrounds)}.checked`), true);
  const [on] = await paperList();
  assert.match(on.text, /Local placeholder position/u);
  const background = on.background.match(/\d+/gu)?.map(Number);
  assert.equal(background?.length, 3);
  assert.notDeepEqual(background, [255, 255, 255]);
  const withBackground = await exportPdf(name, 'background-enabled', 1);
  const bitmap = control('input', '使用引擎位图打印');
  await mouseClick(bitmap);
  await valueOf(range, '1');
  await valueOf(range, '2');
  await until(() => evaluate(`Boolean(${ui(paper + '[data-print-source-slide="2"] img[data-slide-layout-hash]')}?.naturalWidth && ${ui(pdfAction)})`),
    'the final requested slide has an engine image and enables PDF output');
  assert.equal(await evaluate(`${ui(paper + ' img')}.naturalWidth`), 1920);
  const imagePdf = await exportPdf(name, 'engine-bitmap', 1);
  assert.ok(pixelsOfColor(raster(imagePdf, 1), background) > .7);
  await mouseClick(bitmap);
  await mouseClick(backgrounds);
  const [off] = await paperList();
  assert.deepEqual(off, { ...on, background: 'rgb(255, 255, 255)' });
  const withoutBackground = await exportPdf(name, 'background-disabled', 1);
  assert.deepEqual(outputText(withoutBackground), outputText(withBackground));
  const originalPixels = pixelsOfColor(raster(withBackground, 1), background);
  const suppressedPixels = pixelsOfColor(raster(withoutBackground, 1), background);
  assert.ok(originalPixels > .7 && suppressedPixels === 0, 'remove only the authored slide background in real PDF bytes');
  assert.ok(pixelsOfColor(raster(withoutBackground, 1), [255, 255, 255]) > .7);
  await valueOf(layout, 'notes');
  assert.equal(await evaluate(`getComputedStyle(${ui(paper + ' > .slide-surface')}).backgroundColor`), off.background);
  await valueOf(layout, 'handouts3');
  assert.equal(await evaluate(`getComputedStyle(${ui(paper + ' [data-print-source-slide="2"]')}).backgroundColor`), off.background);
  await close();
  assert.equal(await revision(deckId), before);
  assert.deepEqual(readFileSync(join(project, name)), original);
  await toggleMax(false);

  const originalReview = readFileSync(join(project, reviewDeck));
  await openOffice(reviewDeck, '.slide-surface[data-document-page="1"]');
  const reviewId = await activeDocument();
  const reviewRevision = await revision(reviewId);
  await hit('show the actual authored comment markers in the editor', '.document-reading-controls button[aria-label="批注窗格"]');
  await until(() => evaluate(`Boolean(${ui('.document-pages [data-slide-comment-marker]')})`), 'the opened source visibly presents comment markers');
  await open();
  await valueOf(layout, 'slides');
  await valueOf(range, '2');
  assert.equal(await evaluate(`${ui(comments)}.checked`), false);
  const content = await paperList();
  assert.deepEqual(content.map(sheet => [sheet.slide, sheet.layout, sheet.adornments]), [[2, 'slides', 0]]);
  const clean = await exportPdf(reviewDeck, 'comments-disabled', 1);
  await mouseClick(comments);
  const withComments = await paperList();
  assert.deepEqual(withComments.map(sheet => [sheet.side, sheet.slide, sheet.layout, sheet.adornments]), [[1, 2, 'slides', 0], [2, 2, 'comments', 0]]);
  assert.deepEqual(withComments[0], content[0]);
  const thread = 'Check the heading on the transfer drawing.';
  const reply = 'The dispatch team verified the drawing heading.';
  assert.ok(withComments[1].text.includes(thread) && withComments[1].text.includes(reply));
  const annotated = await exportPdf(reviewDeck, 'slide-two-comments', 2);
  assert.deepEqual(raster(annotated, 1), raster(clean, 1), 'the opt-in comment appendix preserves every slide pixel');
  assert.ok(!outputText(clean)[0].includes(thread));
  const printedComments = outputText(annotated)[1];
  for (const phrase of [thread, reply, 'Mira Quay', 'Jun Narrows']) assert.ok(printedComments.includes(phrase), phrase);
  const legacy = 'Confirm the gauge reference before dispatch.';
  assert.ok(!printedComments.includes(legacy));
  await valueOf(range, '1–2');
  await valueOf(layout, 'handouts3');
  const mixed = await paperList();
  assert.deepEqual(mixed.map(sheet => [sheet.layout, sheet.slide]), [['handout', null], ['comments', 1], ['comments', 2]]);
  assert.ok(mixed[1].text.includes(legacy) && mixed[1].text.includes('Review dispatch readiness for this slide.'));
  const handout = await exportPdf(reviewDeck, 'handout-with-review-appendix', 3);
  const handoutText = outputText(handout);
  assert.match(handoutText[0], /Embedded artwork and links/u);
  assert.ok(handoutText[1].includes(legacy) && handoutText[2].includes(reply));
  execFileSync('pdftoppm', ['-f', '2', '-l', '3', '-r', '96', '-png', handout, join(directory, 'review-appendix')]);
  await valueOf(display, 'single');
  await hit('open the first printed comment appendix sheet', control('button', '下一张纸') + ':not(:disabled)');
  await shot('pptx-ui-030-explicit-comments-output');
  await close();
  assert.equal(await revision(reviewId), reviewRevision);
  assert.deepEqual(readFileSync(join(project, reviewDeck)), originalReview);
  writeFileSync(join(directory, 'print-options-proof.json'), JSON.stringify({
    background, originalPixels, suppressedPixels, sameReviewSlidePixels: true, handoutSheets: mixed, scopedThreads: printedComments,
  }, null, 2) + '\n');
  passed('PPTX-UI-030 explicit scoped comment appendix and clean presentation pages', 'PPTX-120 background and review output matched by real PDFs');
}

export async function checkPptxNativePrintDesktop(context) {
  const { activeDocument, call, desktopPid, evaluate, hit, host, mouseClick, openOffice, passed, project, savedChecklistSamples,
    ui, until, valueOf } = context;
  const probe = process.env.MOKREW_PPTX_NATIVE_PRINT_PROBE;
  assert.ok(probe, 'provide the macOS native print panel probe');
  const source = readFileSync(join(project, name));
  await openOffice(name, '.slide-surface[data-document-page="1"]');
  const id = await activeDocument();
  const before = await host.runtime.dispatch('document.status', { id });
  await hit('open the editable presentation print plan', '.document-reading-controls button[aria-label="打印预览"]');
  await valueOf(layout, 'handouts3');
  await valueOf(range, '2–6');
  await call('Page.bringToFront');
  await evaluate(`window.pptxNativePrintPlan = undefined;
    const observer = new MutationObserver(() => {
      const output = document.querySelector('.office-print-export.slide-print-export');
      if (!output) return;
      window.pptxNativePrintPlan = Array.from(output.querySelectorAll('.print-page'), sheet => ({
        width: sheet.style.width, height: sheet.style.minHeight,
        slides: Array.from(sheet.querySelectorAll('[data-print-source-slide]'), slide => Number(slide.dataset.printSourceSlide)),
      }));
      observer.disconnect();
    });
    observer.observe(document.body, { childList: true });`);
  // A system print panel can suspend Chromium's mouse-release response until it is dismissed.
  const [click, observed] = await Promise.allSettled([
    mouseClick(control('button', '打印') + ':not(:disabled)'),
    promisify(execFile)(probe, [String(desktopPid), '2'], { encoding: 'utf8', timeout: 24_000 }),
  ]);
  if (observed.status === 'rejected') throw observed.reason;
  if (click.status === 'rejected' && !String(click.reason).includes('Window script timed out: Input.dispatchMouseEvent')) throw click.reason;
  const native = JSON.parse(observed.value.stdout);
  assert.ok(native.cancelled && native.controls.includes('PDF'), 'verify and cancel the native print panel');
  await until(() => evaluate('Boolean(window.pptxNativePrintPlan) && !document.querySelector(".office-print-frame, .office-print-export") && Boolean(' + ui(modal) + ')'),
    'cancel native printing and clean up its presentation-only output');
  const plan = await evaluate('window.pptxNativePrintPlan');
  assert.deepEqual(plan, [
    { width: '720px', height: '960px', slides: [2, 3, 5] }, { width: '720px', height: '960px', slides: [6] },
  ]);
  await hit('close the paper preview after cancelling native printing', control('button', '关闭'));
  assert.equal((await host.runtime.dispatch('document.status', { id })).revision, before.revision);
  assert.deepEqual(readFileSync(join(project, name)), source);
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'native-print-panel-proof.json'), JSON.stringify({ native, plan }, null, 2) + '\n');
  assert.ok(native.controls.some(control => /All\s*2\s*pages|所有\s*2\s*页/iu.test(control)), 'native print dialog shows both sheets: ' + JSON.stringify(native.controls));
  passed('PPTX-120 native macOS print panel, cancel and restore editor');
}

export async function checkPptxPrintDesktop(context) {
  const { activeDocument, openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, ui, valueOf, resize, shot,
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
  const settings = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() }))
    .content.presentation.printProperties;
  const paperNumbers = () => evaluate(`${sheets('')}.map(sheet => [
    ...sheet.querySelectorAll(':scope > .slide-shape [data-slide-field="slidenum"]'),
  ].map(node => node.textContent))`);

  await resize(1536, 968);
  await openOffice(name, '.slide-surface[data-document-page="1"]');
  await printOpen();
  await count(2, '[data-slide-print-layout="handout"]:not([hidden])');
  assert.deepEqual(await paperNumbers(), [['1'], ['2']]);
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
    await until(() => finishedOutput(handoutPath), 'save the rendered two-page handout PDF', 30_000);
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
`, handoutPath, ...Object.values(witness), 'Sunset palette', '1', '2', '‹#›'], { encoding: 'utf8' }));
  assert.equal(pdfGeometry.pages, 2);
  for (const [page, regions] of handoutGeometry.entries()) for (const region of regions) {
    assert.ok(pdfGeometry.positions.some(position => position.page === page && position.query === witness[region.slide]
        && position.left >= region.left - .014 && position.top >= region.top - .014
        && position.right <= region.right + .014 && position.bottom <= region.bottom + .014),
      'PDF places native slide ' + region.slide + ' in the same preview slot ' + JSON.stringify({ region, pdfGeometry }));
  }
  assert.ok(!pdfGeometry.positions.some(position => position.query === 'Sunset palette'));
  assert.ok(!pdfGeometry.positions.some(position => position.query === '‹#›'));
  for (const page of [0, 1]) assert.ok(pdfGeometry.positions.some(position =>
    position.query === String(page + 1) && position.page === page && position.left > .8 && position.top > .85),
  'draw the matching resolved sheet number in the actual handout footer');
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
  assert.deepEqual(await paperNumbers(), [['2'], ['4'], ['5']]);

  const downloads = join(project, 'presentation-print-output');
  mkdirSync(downloads);
  const pdfPath = join(downloads, name.replace(/\.pptx$/u, '.pdf'));
  await call('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: downloads });
  try {
    await hit('export the displayed print range to PDF', control('button', '导出 PDF') + ':not(:disabled)');
    await until(() => finishedOutput(pdfPath), 'presentation print PDF finished downloading', 30_000);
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
  const originalSettings = await settings();
  await openFileMenu();
  await hit('open print preview from the editing ribbon', '[role=menuitem][aria-label="打印预览"]');
  await count(2, '[data-slide-print-layout="handout"]');
  await valueOf(layout, 'notes');
  await valueOf(color, 'gray');
  await hit('persist printing of hidden slides', hidden);
  await count(6, '[data-slide-print-layout="notes"]');
  await hit('write print preferences to the native AST', control('button', '保存打印设置'));
  const savedSettings = await until(async () => {
    const plan = await settings();
    return plan.printWhat === 'notes' && plan.colorMode === 'gray' && plan.printHiddenSlides && plan;
  }, 'commit the actual print settings');
  await close();
  const quick = label => '.office-quick-actions button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  await hit('undo printing configuration changes', quick('撤销'));
  await until(async () => JSON.stringify(await settings()) === JSON.stringify(originalSettings), 'restore native handout settings');
  await hit('redo printing configuration changes', quick('重做'));
  await until(async () => JSON.stringify(await settings()) === JSON.stringify(savedSettings), 'recover the native notes settings');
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

export async function checkPptxPrintThemeDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, openOffice, passed, project, resize, savedChecklistSamples, shot,
    tree, ui, until, valueOf } = context;
  const theme = value => applyLiveWorkbenchTheme(context, value);
  const source = join(project, name);
  const original = readFileSync(source);
  const pdfModule = join(tree, 'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/document/pdfDocumentModel.js');
  const { parsePdfDocumentModel } = await import(pathToFileURL(pdfModule));
  const printAction = control('button', '导出 PDF') + ':not(:disabled)';
  const snapshot = () => evaluate(`(() => {
    const preview = ${ui(modal)};
    const sheets = Array.from(preview.querySelectorAll('.office-slide-print-paper'));
    return {
      chrome: getComputedStyle(preview).backgroundColor,
      input: getComputedStyle(${ui(range)}).backgroundColor,
      samePreview: preview === window.pptxThemePrintPreview,
      samePaper: sheets.every((sheet, i) => sheet === window.pptxThemePrintPaper[i]),
      rangeFocus: document.activeElement === ${ui(range)},
      state: {
        range: ${ui(range)}.value, selection: [${ui(range)}.selectionStart, ${ui(range)}.selectionEnd],
        layout: ${ui(layout)}.value, color: ${ui(color)}.value, hidden: ${ui(hidden)}.checked,
        pages: sheets.map(sheet => ({
          box: [sheet.getBoundingClientRect().width, sheet.getBoundingClientRect().height],
          background: getComputedStyle(sheet).backgroundColor,
          number: sheet.querySelector(':scope > .slide-shape [data-slide-field="slidenum"]')?.textContent,
          slides: Array.from(sheet.querySelectorAll('[data-print-source-slide]'), slide => {
            const view = getComputedStyle(slide);
            return { page: Number(slide.dataset.printSourceSlide), background: view.backgroundColor, filter: view.filter };
          }),
          decorators: sheet.querySelectorAll('.office-slide-resize-handles, [data-slide-comment-marker], .office-slide-animation-marker').length,
        })),
      },
    };
  })()`);

  async function downloadHandout(mode) {
    const directory = join(project, 'handout-appearance-' + mode);
    mkdirSync(directory);
    const pdf = join(directory, name.replace(/\.pptx$/u, '.pdf'));
    await call('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: directory });
    try {
      await hit('export the live handout in the ' + mode + ' workbench', printAction);
      await until(() => finishedOutput(pdf),
        'finish downloading the actual ' + mode + ' handout PDF', 30_000);
    } finally { await call('Page.setDownloadBehavior', { behavior: 'default' }) }
    const pages = parsePdfDocumentModel(readFileSync(pdf)).getPages();
    const sizes = pages.map(page => {
      const [left, top, right, bottom] = page.mediaBox;
      return [right - left, bottom - top].map(Math.round);
    });
    assert.deepEqual(sizes, [[540, 720], [540, 720]]);
    const prefix = join(directory, 'handout');
    execFileSync('pdftoppm', ['-cropbox', '-r', '96', '-png', pdf, prefix]);
    const rasters = pages.map((_, index) => readFileSync(prefix + '-' + (index + 1) + '.png'));
    return { pdf, rasters, sizes };
  }

  await resize(1536, 968);
  await theme('dark');
  await openOffice(name, '.slide-surface[data-document-page="1"]');
  const id = await activeDocument();
  const revision = (await host.runtime.dispatch('document.status', { id })).revision;
  await hit('open the native handout preview', '.document-reading-controls button[aria-label="打印预览"]');
  await valueOf(layout, 'handouts3');
  await valueOf(color, 'clr');
  await valueOf(range, '2–6');
  await until(() => evaluate(`document.querySelectorAll(${JSON.stringify(paper)}).length === 2`), 'paint the two physical handout pages');
  await evaluate(`window.pptxThemePrintPreview = ${ui(modal)};
    window.pptxThemePrintPaper = Array.from(document.querySelectorAll(${JSON.stringify(paper)}));
    ${ui(range)}.focus(); ${ui(range)}.setSelectionRange(0, 1);`);
  const dark = await snapshot();
  assert.deepEqual(dark.state.pages.map(page => page.slides.map(slide => slide.page)), [[2, 3, 5], [6]]);
  assert.ok(dark.state.pages.every(page => !page.decorators));
  assert.deepEqual(dark.state.pages.map(page => page.number), ['1', '2']);
  await shot('pptx-ui-038-handout-live-dark');
  const darkPdf = await downloadHandout('dark');
  await theme('light');
  const light = await snapshot();
  assert.ok(light.samePreview && light.samePaper && light.rangeFocus);
  assert.notEqual(light.chrome, dark.chrome);
  assert.notEqual(light.input, dark.input);
  assert.deepEqual(light.state, dark.state);
  await shot('pptx-ui-038-handout-live-light');
  const lightPdf = await downloadHandout('light');
  assert.deepEqual(lightPdf.rasters, darkPdf.rasters, 'every page of the actual handout PDF must paint identically');
  await theme('dark');
  assert.deepEqual(await snapshot(), dark);
  await hit('leave the same live print preview', control('button', '关闭'));
  await until(() => evaluate('!' + ui(modal)), 'return to the same presentation');
  assert.equal(await activeDocument(), id);
  assert.equal((await host.runtime.dispatch('document.status', { id })).revision, revision);
  assert.deepEqual(readFileSync(source), original);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    for (const [mode, output] of [['dark', darkPdf], ['light', lightPdf]]) {
      copyFileSync(output.pdf, join(savedChecklistSamples, 'pptx-42-handout-workbench-' + mode + '.pdf'));
      for (const [index, raster] of output.rasters.entries()) {
        writeFileSync(join(savedChecklistSamples, 'pptx-42-handout-' + mode + '-page-' + (index + 1) + '.png'), raster);
      }
    }
    writeFileSync(join(savedChecklistSamples, 'pptx-42-handout-theme-proof.json'), JSON.stringify({
      dark, light, revision, pdfPageSizes: darkPdf.sizes,
      pageHashes: darkPdf.rasters.map(image => createHash('sha256').update(image).digest('hex')),
    }, null, 2) + '\n');
  }
  passed('PPTX-UI-038 live print controls and pixel-identical handout PDFs');
}

// K173 / K201. Exercise the paper and the field values users see before printing.
const paper57 = 'pptx-57-handout-paper-slide-fields-and-notes.pptx';
export const pptxPaperPrintFixtures = [paper57];
export async function checkPptxPaperPrintDesktop({ activeDocument, evaluate, hit, host, openOffice, passed, project, ui, valueOf }) {
  const path = join(project, paper57), bytes = readFileSync(path);
  await openOffice(paper57, '.slide-surface[data-document-page="1"]');
  const id = await activeDocument();
  const status = () => host.runtime.dispatch('document.status', { id });
  const inspect = async () => {
    const { slideSize, notesSize, printProperties } = (await host.runtime.dispatch('document.preview', { id })).content.presentation;
    return { slideSize, notesSize, printProperties, revision: (await status()).revision };
  };
  const before = await inspect();
  const open = () => hit('preview the authored handout plan', '.document-reading-controls button[aria-label="打印预览"]');
  const close = () => hit('discard temporary paper choices', control('button', '关闭'));
  const plan = () => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(paper)}), sheet => {
    const items = [sheet, ...sheet.querySelectorAll('[data-print-source-slide]')].filter(n=>n.dataset.printSourceSlide);
    const bounds = sheet.getBoundingClientRect(), grid = sheet.querySelector('.office-handout-master-layout')?.getBoundingClientRect();
    return {
      slides: items.map(n=>Number(n.dataset.printSourceSlide)), text:sheet.textContent,
      width:bounds.width, height:bounds.height, sheet:Number(sheet.dataset.slidePrintPaper),
      number:sheet.querySelector(':scope > .slide-shape [data-slide-field="slidenum"]')?.textContent,
      fits:!grid || items.every(n=>{const r=n.getBoundingClientRect();return r.width>5 && r.height>5 &&
        r.top>=grid.top-1 && r.left>=grid.left-1 && r.bottom<=grid.bottom+1 && r.right<=grid.right+1}),
      slot:items[0]?.getBoundingClientRect().width
    };
  })`);
  await open();
  const visible = [1, 2, 3, 5, 6];
  for (const format of ['slides', 'notes']) {
    await valueOf(layout, format);
    const pages = await plan();
    assert.deepEqual(pages.map(p=>p.slides), visible.map(i=>[i]));
    const { width, height } = format === 'notes' ? before.notesSize : before.slideSize;
    assert.ok(pages.every(p=>Math.abs(p.width / p.height - width / height)<0.002));
    if (format === 'notes') assert.ok(pages.every((p,i)=>p.text.includes('Slide '+visible[i]+' briefing notes')));
  }
  for (const n of [1, 2, 3, 4, 6, 9]) {
    await valueOf(layout, 'handouts' + n);
    const pages = await plan();
    assert.deepEqual(pages.map(p=>p.slides),Array.from({length:Math.ceil(visible.length/n)},(_,i)=>visible.slice(i*n,i*n+n)));
    assert.ok(pages.every((p,i)=>p.fits && p.sheet===i+1 && p.number===String(i+1) && Math.abs(p.slot-pages[0].slot)<1),
      'stable handout slots and paper numbers '+n+' '+JSON.stringify(pages.map(({text,...p})=>p)));
  }
  await valueOf(layout,'handouts2');
  await valueOf(range,'2–6');
  await hit('include the hidden slide just for this preview',hidden);
  assert.deepEqual((await plan()).map(p=>p.slides),[[2,3],[4,5],[6]]);
  await close();
  assert.deepEqual(await inspect(),before);
  await open();
  assert.equal(await evaluate(ui(layout)+'.value'),'handouts3');
  assert.deepEqual((await plan()).map(p=>p.slides),[[1,2,3],[5,6]]);
  await close();
  assert.deepEqual(readFileSync(path),bytes);
  passed('K173 K201 57 slides, notes and six handout layouts, printed numbers, slot bounds and temporary overrides');
}

export const pptxPageProofFixtures=['pptx-73-native-shape-picture-appearance.pptx'];
export async function checkPptxPageProofDesktop(context) {
  const {activeDocument,call,evaluate,hit,host,mouseClick,openOffice,passed,project,resize,ui,until,valueOf,toggleMax,savedChecklistSamples}=context;
  const engine=join(context.tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js');
  const {createPptxDocumentSession:open}=await import(pathToFileURL(engine));
  const file=pptxPageProofFixtures[0], path=join(project,file);
  const title='按季度检查数据更新情况保证本机演示页面完整清楚';
  const d=open(file,readFileSync(path));
  const target={slideId:'256',shapeId:'2'};
  const settings={radius:8,color:'#19263B',opacity:85,direction:0,distance:22};
  d.apply({kind:'document.batch',commands:[
    {kind:'presentation.setShapeEffect',...target,shapeId:'4',effect:'outerShdw',settings},
    {kind:'presentation.setShapeStyle',...target,shapeId:'5',fill:{color:'#0080FF',transparency:50}},
    {kind:'presentation.setShapeTransform',...target,bounds:{x:700000,y:100000,width:2290000,height:1320000}},
    {kind:'presentation.setShapeText',...target,paragraphs:[{runs:[{text:title,fontSize:18,fontFamily:'PingFang SC'}]}]},
    {kind:'presentation.setShapeTransform',...target,shapeId:'3',bounds:{x:3800000,y:410000,width:7200000,height:900000}},
    {kind:'presentation.setTextHyperlink',...target,shapeId:'3',range:{start:0,end:5},hyperlink:{kind:'external',target:'https://example.invalid/slides'}}
  ]});
  const source=d.serialize();
  const query=width=>d.preview({view:'pptx-agent-ast',selector:{scope:'layout',detail:true,page:1,shapeId:'2',width}}).pptx.boxes.items[0];
  const expected=query(1280);
  const breaks=expected.lines.map(line=>title.slice(line.start,line.end));
  assert.equal(breaks.length,3);
  assert.deepEqual(expected.clippedRanges,[]);
  assert.deepEqual(expected.overflow,{x:0,y:0});
  for(const w of [640,1920,2560]) {
    assert.deepEqual(query(w).lines,expected.lines);
    assert.deepEqual(query(w).characters,expected.characters);
  }
  const png=d.preview({view:'pptx-agent-page',selector:{page:1,width:1920,output:'print'}});
  d.close();
  writeFileSync(path,source);
  const first='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const output=savedChecklistSamples || join(project,'proof-73');
  mkdirSync(output,{recursive:true});
  await resize(1600,960);
  await openOffice(file,first);
  const id=await activeDocument();
  const status=()=>host.runtime.dispatch('document.status',{id});
  const anchor=async()=> (await host.runtime.dispatch('document.preview',{id,view:'pptx-agent-ast',selector:{scope:'slide',page:1}})).content;
  const initial=await anchor();
  const before=await status();
  const measure=selector=>evaluate(`(async()=>{
    await document.fonts.ready;
    await new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)));
    const root=${ui(selector)};
    const p=[...root.querySelectorAll('.slide-text-paragraph')].find(el=>el.textContent===${JSON.stringify(title)});
    if (!p) return {error:'no title',text:root.innerText.slice(0,200)};
    const lines=new Map(), walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
    const range=document.createRange();
    let node;
    while((node=walker.nextNode()))for(let i=0;i<node.length;i++){
      range.setStart(node,i); range.setEnd(node,i+1);
      const y=Math.round(range.getBoundingClientRect().y);
      lines.set(y,(lines.get(y)||'')+range.toString());
    }
    const shape=p.closest('.slide-shape');
    return {lines:[...lines.values()],overflow:!!shape.querySelector('.slide-text-overflow:not([hidden])')};
  })()`);
  if (before.mode!=='read') await hit('view in read mode','.document-mode[aria-label="只读"]');
  for (const mode of ['read','edit']) {
    if(mode==='edit')await hit('enter native edit','.document-mode[aria-label="编辑"]');
    const zoom=(mode==='edit'?'.slide-status-tools':'.document-reading-controls:not([hidden])')+' input[data-zoom]';
    await until(()=>evaluate('Boolean('+ui(zoom)+')'),'mount '+mode+' zoom controls');
    for(const scale of [50,100,200]) {
      await valueOf(zoom,scale+'%');
      await until(()=>evaluate(ui(zoom)+'.value==="'+scale+'%"'),'apply '+scale+'%');
      const actual=await measure(first);
      console.log(mode,scale,actual);
      assert.deepEqual(actual,{lines:breaks,overflow:false});
    }
  }
  await hit('leave editor without changing the slide','.document-mode[aria-label="只读"]');
  await hit('print from the same revision','.document-reading-controls button[aria-label="打印预览"]');
  await until(()=>evaluate('Boolean('+ui(layout)+')'),'mount print layout');
  await valueOf(layout,'slides');
  await valueOf(range,'1');
  assert.deepEqual(await measure(paper),{lines:breaks,overflow:false});
  const bitmap=control('input','使用引擎位图打印');
  const pdfAction=control('button','导出 PDF')+':not(:disabled)';
  for(const mode of ['standard','bitmap']){
    if(mode==='bitmap') {
      await mouseClick(bitmap);
      await until(()=>evaluate(`Boolean(${ui(paper+' img[data-slide-layout-hash]')}?.naturalWidth && ${ui(pdfAction)})`),'load snapshot bitmap');
      assert.equal(await evaluate(ui(paper+' img')+'.dataset.slideLayoutHash'),png.metadata.layoutHash);
    }
    const directory=join(output,mode);
    mkdirSync(directory,{recursive:true});
    const pdf=join(directory,file.replace('.pptx','.pdf'));
    await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:directory});
    try {
      await hit('export the '+mode+' PDF',pdfAction);
      await until(()=>finishedOutput(pdf),'complete PDF',30000);
    } finally {await call('Page.setDownloadBehavior',{behavior:'default'})}
    const result=JSON.parse(execFileSync('swift',['-e',`
import Foundation
import PDFKit
let doc = PDFDocument(url: URL(fileURLWithPath: CommandLine.arguments[1]))!
let p = doc.page(at: 0)!
let size = p.bounds(for: .mediaBox)
let report: [String:Any] = ["pages":doc.pageCount, "width":size.width, "height":size.height, "text":p.string ?? "",
  "urls":p.annotations.compactMap { $0.url?.absoluteString ?? ($0.action as? PDFActionURL)?.url?.absoluteString }]
print(String(decoding: try JSONSerialization.data(withJSONObject: report), as: UTF8.self))
`,pdf],{encoding:'utf8'}));
    console.log(mode,result);
    assert.equal(result.pages,1);
    assert.ok(Math.abs(result.width-960)<1 && Math.abs(result.height-540)<1);
    if (mode==='standard') {
      for (const line of breaks) assert.ok(result.text.replace(/\s/gu,'').includes(line));
      assert.ok(result.urls.includes('https://example.invalid/slides'));
    } else assert.equal(result.text.trim(),'');
    const bytes=execFileSync('pdftoppm',['-singlefile','-r','72',pdf],{maxBuffer:4000000});
    const start=bytes.indexOf(Buffer.from('\n255\n'))+5;
    const rgb=(x,y)=>[...bytes.subarray(start+3*(960*y+x),start+3*(960*y+x)+3)];
    const translucent=rgb(342,261);
    const shadow=rgb(199,261);
    console.log('pixels',translucent,shadow);
    assert.ok(Math.abs(translucent[0]-126)<15 && Math.abs(translucent[1]-190)<15 && translucent[2]>230);
    assert.ok(shadow[0]<140 && shadow[2]>shadow[0]);
  }
  await hit('leave print preview',control('button','关闭'));
  const after=await status();
  assert.deepEqual([after.cursor,after.dirty],[before.cursor,before.dirty]);
  assert.deepEqual(await anchor(),initial);
  assert.deepEqual(readFileSync(path),source);
  await toggleMax(false);
  passed('K119 K129 K200 Chinese line ranges, zoom, transparency, shadows, searchable and raster PDF');
}
export async function checkPptxPrintMatrixDesktop(context) {
  const { activeDocument, openOffice, evaluate, until, hit, ui, valueOf, resize, shot, call, host, project, savedChecklistSamples, passed } = context;
  const path=join(project,name), original=readFileSync(path);
  const digest=bytes=>createHash('sha256').update(bytes).digest('hex');
  await resize(1540,980);
  await openOffice(name,'.slide-surface[data-document-page="1"]');
  const id=await activeDocument();
  const revision=async()=>(await host.runtime.dispatch('document.status',{id})).revision;
  const start=await revision();
  await hit('preview the same active version','.document-reading-controls button[aria-label="打印预览"]');
  await until(()=>evaluate('Boolean('+ui(layout)+')'),'mount print preview');
  const order=control('select','讲义排列顺序');
  const titles=['Layout color mapping','Local placeholder position','Master strip hidden','Sunset palette','Local background','Master paper fallback'];
  const chosen=[1,2,3,5,6];
  const report={source:name,sha256:digest(original),revision:start,results:[]};
  const preview=()=>evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(paper)}),sheet=>{
    const bounds=sheet.getBoundingClientRect();
    const nodes=[sheet,...sheet.querySelectorAll('[data-print-source-slide]')].filter(el=>el.dataset.printSourceSlide);
    return {
      text:sheet.textContent,number:sheet.querySelector(':scope > .slide-shape [data-slide-field="slidenum"]')?.textContent,slot:nodes.map(el=>{const r=el.getBoundingClientRect();return {
        index:Number(el.dataset.printSourceSlide),x:(r.x-bounds.x)/bounds.width,y:(r.y-bounds.y)/bounds.height,
        width:r.width/bounds.width,height:r.height/bounds.height
      }}),lines:sheet.querySelectorAll('.office-handout-note-lines > div > div').length,
      ratio:bounds.width/bounds.height
    }
  })`);
  await valueOf(range,'1-6');
  const variants=['slides','notes','outline','handouts1','handouts2','handouts3','handouts4','handouts6','handouts9'];
  for(const variant of variants) {
    await valueOf(layout,variant);
    const count=Number(variant.replace('handouts',''))||1;
    const handout=variant.startsWith('handouts');
    assert.equal(await evaluate(ui(order)+'.hidden'),!handout);
    for(const flow of count>=4?['row','column']:['row']) {
      if(handout)await valueOf(order,flow);
      const pages=await preview();
      assert.deepEqual(pages.map(p=>p.slot.map(o=>o.index)),Array.from({length:Math.ceil(chosen.length/count)},(_,i)=>chosen.slice(i*count,i*count+count)));
      const output=join(project,'printed-'+variant+'-'+flow);
      mkdirSync(output);
      const file=join(output,name.replace(/\.pptx$/u,'.pdf'));
      await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:output});
      try {
        await hit('export actual '+variant+' '+flow,control('button','导出 PDF')+':not(:disabled)');
        await until(()=>finishedOutput(file),'complete '+variant,30000);
      } finally { await call('Page.setDownloadBehavior',{behavior:'default'}) }
      const actual=JSON.parse(execFileSync('swift',['-e',`
import Foundation
import PDFKit
let pdf=PDFDocument(url:URL(fileURLWithPath:CommandLine.arguments[1]))!
let sheets = (0..<pdf.pageCount).map { i -> [String:Any] in
  let sheet=pdf.page(at:i)!
  let box=sheet.bounds(for:.mediaBox)
  let anchors=CommandLine.arguments.dropFirst(2).compactMap { title -> [String:Any]? in
    guard let found=pdf.findString(title,withOptions:[]).first(where: { $0.pages.contains(sheet) }) else { return nil }
    let r=found.bounds(for:sheet)
    return ["title":title,"left":r.minX/box.width,"top":(box.height-r.maxY)/box.height]
  }
  return ["width":box.width,"height":box.height,"text":sheet.string ?? "","anchors":anchors]
}
print(String(decoding:try JSONSerialization.data(withJSONObject:sheets),as:UTF8.self))
`,file,...titles],{encoding:'utf8'}));
      assert.equal(actual.length,pages.length);
      for(const [i,page] of pages.entries()) {
        const pdf=actual[i];
        assert.ok(Math.abs(pdf.width/pdf.height-page.ratio)<0.003);
        assert.equal(page.lines,count===3?6*page.slot.length:0);
        if(count===3) {
          const n=String(i+1);
          const ppm=execFileSync('pdftoppm',['-r','72','-f',n,'-l',n,'-singlefile',file],{maxBuffer:3_000_000});
          const [header,width,height]=/^P6\s+(\d+)\s+(\d+)\s+255\s/u.exec(ppm.subarray(0,64).toString('latin1'));
          const pixels=ppm.subarray(header.length);
          pdf.ruledRows=[];
          for(let y=Math.floor(height*.14);y<height*.84;y++) {
            let hits=0;
            for(let x=Math.floor(width*.62);x<width*.86;x++){
              const offset=3*(y*width+x);
              const r=pixels[offset],g=pixels[offset+1],b=pixels[offset+2];
              if(r>=125&&r<=225&&Math.max(r,g,b)-Math.min(r,g,b)<20)hits++;
            }
            if(hits>width*.21)pdf.ruledRows.push(y);
          }
          assert.equal(pdf.ruledRows.length,page.lines);
        }
        if(count>=4&&page.slot.length>=2) {
          const [one,two]=page.slot;
          assert.ok(flow==='row'?two.x>one.x&&Math.abs(two.y-one.y)<.01:two.y>one.y&&Math.abs(two.x-one.x)<.01);
        }
        for(const slot of page.slot) {
          const title=titles[slot.index-1];
          assert.ok(page.text.includes(title),title+' on paper preview');
          const pos=pdf.anchors.find(a=>a.title===title);
          assert.ok(pos&&pos.left>slot.x-.018&&pos.top>slot.y-.018&&pos.left<slot.x+slot.width+.018&&pos.top<slot.y+slot.height+.018,
            JSON.stringify({variant,flow,slot,pdf}));
        }
        for(const text of [page.text,pdf.text]){
          assert.ok(!text.includes('Sunset palette'));
          const notes=variant==='notes';
          assert.equal(text.includes('briefing notes'),notes);
          if(notes)assert.ok(text.includes('Slide '+page.slot[0].index+' briefing notes'));
          if(notes||handout) {
            const footer='Field operations · '+(notes?'Notes':'Handout');
            const number=notes?page.slot[0].index:i+1;
            assert.ok(text.includes(footer)&&!text.includes('‹#›'),text);
            assert.equal(page.number,String(number));
            assert.equal(pdf.text.trim().split(/\s+/u).at(-1),String(number));
          }
        }
      }
      assert.equal(await revision(),start);
      report.results.push({variant,flow,pages,actual,sha256:digest(readFileSync(file))});
      if(savedChecklistSamples)copyFileSync(file,join(savedChecklistSamples,variant+'-'+flow+'.pdf'));
      if(count===3)await shot('three-up-handout-with-ruled-sidebar');
    }
  }
  await hit('discard print plan',control('button','关闭'));
  assert.equal(await revision(),start);
  assert.deepEqual(readFileSync(path),original);
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'print-matrix.json'),JSON.stringify(report,null,2)+'\n');
  passed('PL-35 U-S14 U-S15 single, notes, outline, six handout counts and row/column PDF slots');
}
const photos='pptx-23-picture-editing-and-shared-assets.pptx';
const extraDeck='pptx-01-operations-briefing.pptx';
export const pptxOutputFixtures=[name,photos,extraDeck];
export const checkPptxOutputDesktop = context => checkPublishedFiles(context, true);
export const checkPptxStandaloneOutputDesktop = context => checkPublishedFiles(context, false);

async function checkPublishedFiles(context, protection) {
  const { tree,project,savedChecklistSamples,openOffice,hit,activeDocument,host,ui,evaluate,resize,shot,until,toggleMax,passed }=context;
  const {createPptxDocumentSession:create}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const root=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/document');
  assert.equal(existsSync(join(tree,'node_modules/@mokrew/growth.document.pdf')),protection);
  const parse=protection ? (await import(pathToFileURL(join(root,'pdfDocumentModel.js')))).parsePdfDocumentModel : undefined;
  const checkPages=file=>{
    if(parse) assert.equal(parse(readFileSync(file)).getPages().length,2);
    const info=execFileSync('pdfinfo',[file],{encoding:'utf8'});
    assert.match(info,/^Pages:\s+2\s*$/mu);
    assert.match(info,/^Encrypted:\s+no\s*$/mu);
  };
  const folder=join(project,'presentations-published');mkdirSync(folder);
  const hash=path=>createHash('sha256').update(readFileSync(path)).digest('hex');
  const originals={};
  const surface='.document-body .slide-surface:not([hidden])';
  const dialog='dialog.pptx-publish[open]';
  const ctl=label=>dialog+' [aria-label='+JSON.stringify(label)+']';
  const press=label=>hit(label,ctl(label));
  const set=(label,value)=>evaluate('(()=>{const c='+ui(ctl(label))+'; c.value='+JSON.stringify(value)+'; c.dispatchEvent(new Event("input",{bubbles:true}))})()');
  const get=(label,key='value')=>evaluate(ui(ctl(label))+'.'+key);
  const list=()=>evaluate('Array.from(document.querySelectorAll(".pptx-publish[open] .pptx-assembly-row:has(input:checked)"),n=>n.dataset.presentation)');
  const label=source=>'输出页码 · '+source;
  const feedback=()=>evaluate(ui(dialog+' output')+'.textContent');
  const status=async id=>host.runtime.dispatch('document.status',{id});
  const log=[];
  await resize(1760,1030);
  for(const file of [name,photos]){
    await openOffice(file,surface);
    const id=await activeDocument();
    originals[file]={id,revision:(await status(id)).revision,sha256:hash(join(project,file))};
    if(file!==photos)await toggleMax(false);
  }
  const ribbon='.document-ribbon:not([hidden]) ';
  await hit('enter presentation editor','.document-mode[aria-label="编辑"]');
  await until(async()=>(await status(originals[photos].id)).mode==='edit','settle the editor revision');
  originals[photos].revision=(await status(originals[photos].id)).revision;
  const open=async(caption,tool=false)=>{
    if(tool){
      await hit('switch to tools',ribbon+'[role=tab][aria-label="工具"]');
      await hit(caption,ribbon+'button[aria-label="'+caption+'"]');
    }else{
      await hit('open File',ribbon+'.office-file-menu');
      await hit(caption,'[role=menuitem][aria-label="'+caption+'"]');
    }
    await until(()=>evaluate('document.querySelectorAll(".pptx-publish[open] .pptx-assembly-row").length===2'),'list both presentations');
    assert.deepEqual(await list(),[photos]);
  };
  const work=async(tag,count)=>{
    if(await get('开始输出','disabled'))throw new Error(await feedback());
    await press('开始输出');
    const result=await until(async()=>{
      const text=await feedback();
      return text&&!text.startsWith('正在输出')&&!(await get('开始输出','disabled'))&&text;
    },tag+' publication',60000);
    assert.equal(result,'已输出 '+count,tag+' '+result);
    const paths=await evaluate('Array.from(document.querySelectorAll(".pptx-publish .pptx-assembly-results .text-button"),n=>n.title)');
    const windows=await evaluate(`Array.from(document.querySelectorAll('dialog.pptx-publish'), dialog => ({
      open:dialog.open, names:[...dialog.querySelectorAll('.pptx-assembly-results .text-button')].map(node=>node.title)
    }))`);
    assert.deepEqual(windows,[{open:true,names:paths}],tag+' '+JSON.stringify(windows));
    assert.equal(paths.length,count,tag+' '+JSON.stringify(windows));
    for(const source of [name,photos]){
      assert.equal(hash(join(project,source)),originals[source].sha256);
      assert.equal((await status(originals[source].id)).revision,originals[source].revision);
    }
    const files=paths.map(path=>{
      const label=path.slice(folder.length+1);
      assert.ok(path.startsWith(folder+'/'),path);
      if(savedChecklistSamples)copyFileSync(path,join(savedChecklistSamples,tag+'-'+label.split('/').at(-1)));
      return {label,bytes:readFileSync(path).length,sha256:hash(path)};
    });
    if(tag==='plain'||tag==='watermarked'||tag.startsWith('scan')||tag==='repeat'){
      const ppm=execFileSync('pdftoppm',['-f','1','-l','1','-r','96','-singlefile',paths[0]],{maxBuffer:4_000_000});
      const header='P6\n1280 720\n255\n';
      assert.equal(ppm.subarray(0,header.length).toString(),header);
      files[0].samples=[[92,327],[692,420],[753,298],[810,352],[395,598]].map(([x,y],i)=>{
        const start=header.length+3*(y*1280+x);
        const value=Array.from(ppm.subarray(start,start+3));
        const expected=i<2?[187,84,67]:i===2?[58,117,107]:[211,246,235];
        assert.ok(value.every((c,j)=>Math.abs(c-expected[j])<=3),JSON.stringify({x,y,value}));
        return {x,y,value};
      });
    }
    log.push({tag,files});
    console.log('Output',tag,files.map(f=>[f.label,f.bytes]));
    return paths;
  };
  const textPages=file=>JSON.parse(execFileSync('swift',['-e',
    'import PDFKit;let doc=PDFDocument(url:URL(fileURLWithPath:CommandLine.arguments[1]))!;let pages=(0..<doc.pageCount).map { doc.page(at:$0)!.string ?? "" };print(String(decoding:try JSONEncoder().encode(pages),as:UTF8.self))',file],{encoding:'utf8'}));
  await open('输出为 PDF');
  assert.equal(await get('图片质量'),'2');
  assert.equal(await get('每页幻灯片','disabled'),true);
  assert.equal(await get('原文件位置','checked'),true);
  await press('原文件位置');
  await set('输出目录',folder);
  await press('全选');
  await set(label(photos),'1-2');
  await set(label(name),'7');
  await until(async()=>await get('开始输出','disabled'),'reject invalid ranges');
  await set(label(name),'2,5');
  assert.equal(await get('设置 PDF 密码','disabled'),!protection);
  assert.equal(await get('设置 PDF 密码','parentElement.hidden'),!protection);
  if(protection){
    await press('设置 PDF 密码');
    assert.equal(await get('允许复制','disabled'),true);
    await set('打开密码','Open-fixture-91');
    await set('确认打开密码','different');
    assert.equal(await get('开始输出','disabled'),true);
  }
  await press('取消');
  assert.ok(!existsSync(join(folder,photos.replace('.pptx','.pdf'))));
  await open('输出为 PDF',true);
  await press('原文件位置');await set('输出目录',join(project,photos));
  await press('开始输出');
  await until(async()=>!(await get('开始输出','disabled'))&&(await feedback()).includes(photos),'return to dialog on an invalid output directory');
  assert.equal(hash(join(project,photos)),originals[photos].sha256);
  await set('输出目录',folder);
  await press('全选');await set(label(name),'2,5');await set(label(photos),'1-2');
  const [first,second]=await work('plain',2);
  checkPages(first);
  const showFolder=async path=>{
    await press('打开输出目录');
    const picker='.path-picker[open]';
    await until(()=>evaluate('Boolean('+ui(picker+' .path-picker-row[data-path='+JSON.stringify(path)+']')+')'),'actual generated file in its folder');
    await hit('return to output',picker+' .path-picker-action[aria-label="取消"]');
  };
  await showFolder(first);
  const sourceText=textPages(first);
  const notesText=textPages(second);
  assert.ok(notesText[0].includes('Local placeholder position')&&notesText[1].includes('Local background'));
  await press('添加水印');await set('水印文字','MOKREW 2026');
  await set('水印位置','corner');
  await until(()=>evaluate(ui(dialog+' .pptx-output-watermark')+'?.textContent==="MOKREW 2026"'),'actual preview watermark');
  await shot('publish-batch-watermarked');
  const marked=await work('watermarked',2);
  assert.notEqual(first,marked[0]);
  assert.ok(marked.every(f=>textPages(f).every(page=>page.includes('MOKREW 2026'))));
  assert.ok(!sourceText.some(p=>p.includes('MOKREW 2026')));
  await press(name);
  await press('添加水印');
  await set('输出内容','handout');
  assert.equal(await get('每页幻灯片'),'6');
  assert.equal(await get('讲义顺序','disabled'),false);
  await set('输出内容','slides');
  if(protection){
    const {pdfCryptographyOptions}=await import(pathToFileURL(join(root,'pdfPasswordProtection.js')));
    await press('设置 PDF 密码');
    const user='Open-fixture-91',owner='Edit-fixture-92';
    for(const field of ['打开密码','确认打开密码'])await set(field,user);
    for(const field of ['编辑和提取密码','确认编辑和提取密码'])await set(field,owner);
    await press('允许打印');
    const [encrypted]=await work('protected',1);
    const bytes=readFileSync(encrypted);
    assert.throws(()=>parse(bytes,{...pdfCryptographyOptions,password:'invalid'}));
    const opened=parse(bytes,{...pdfCryptographyOptions,password:user});
    assert.equal(opened.getPages().length,2);
    assert.equal(parse(bytes,{...pdfCryptographyOptions,password:owner}).getPages().length,2);
    const permission=execFileSync('pdfinfo',['-upw',user,encrypted],{encoding:'utf8'}).split('\n').find(s=>s.startsWith('Encrypted:'));
    assert.match(permission,/print:yes copy:no change:no addNotes:no/u);
    log.at(-1).permission=permission;
    await press('设置 PDF 密码');
  }
  await set('输出类型','scan');
  for(const q of ['1','2','3']){
    await set('图片质量',q);
    await set('输出内容','notes');
    await set('输出内容','slides');
    assert.equal(await get('图片质量'),q);
    const [file]=await work('scan'+q,1);
    checkPages(file);
    const dimensions=[...readFileSync(file).toString('latin1').matchAll(/\/Width (\d+)\s+\/Height (\d+)/gu)].map(m=>[Number(m[1]),Number(m[2])]);
    assert.deepEqual(dimensions,[[1280*q,720*q],[1280*q,720*q]]);
    log.at(-1).pixels=dimensions;
    assert.ok(textPages(file).every(p=>!p.trim()));
  }
  await press('取消');
  await open('转图片演示文稿');
  assert.match(await evaluate(ui(dialog+' .office-dependency-notice')+'.innerText'),/文字和对象不能单独编辑/u);
  assert.equal(await get('输出目录'),folder);
  const [flat]=await work('pictures',1);
  const session=create(flat,readFileSync(flat));
  try {
    const deck=session.ast().presentation;
    assert.equal(deck.slides.length,2);
    assert.ok(deck.slides.every(s=>!s.elements.length&&s.background.fill.kind==='image'),JSON.stringify(deck.slides[0].background).slice(0,300));
    const zip=unzipSync(readFileSync(flat));
    log.at(-1).nativePages=deck.slides.map(s=>{
      const xml=Buffer.from(zip[s.partPath]).toString();
      assert.doesNotMatch(xml,/<p:(?:pic|sp|graphicFrame)>/u);
      assert.match(xml,/<p:bg>.*<a:blipFill/su);
      return {id:s.id,objects:s.elements.length,background:s.background.fill.kind};
    });
  }finally{session.close()}
  await press('取消');
  await open('批量输出图片');
  await press('全选');
  await set(label(name),'2');
  await set('图片质量','1');
  for(const mode of ['clr','gray','bw']){
    await set('颜色',mode);
    const paths=await work(mode,3);
    if(mode==='clr'){
      await showFolder(paths[0]);
      const zip=unzipSync(readFileSync(flat));
      const originals=Object.entries(zip).filter(([name])=>name.startsWith('ppt/media/')&&name.endsWith('.png')).sort(([a],[b])=>a.localeCompare(b));
      assert.equal(originals.length,2);
      originals.forEach(([,data],i)=>assert.deepEqual(Buffer.from(data),readFileSync(paths[i])));
    }
    const {createCanvas,loadImage}=await import('@napi-rs/canvas');
    const image=await loadImage(readFileSync(paths[0]));
    const ctx=createCanvas(image.width,image.height).getContext('2d');
    ctx.drawImage(image,0,0);
    const pixels=ctx.getImageData(0,0,image.width,image.height).data;
    const values=new Set();
    let chromatic=0;
    for(let j=0;j<pixels.length;j+=4){
      values.add(pixels[j]);
      if(pixels[j]!==pixels[j+1]||pixels[j+1]!==pixels[j+2])chromatic++;
    }
    assert.equal(chromatic>0,mode==='clr');
    if(mode==='bw')assert.deepEqual([...values].sort((a,b)=>a-b),[0,255]);
    else assert.ok(values.size>64);
    log.at(-1).pixelChecks={chromatic,levels:values.size};
  }
  await press('取消');
  await open('其他输出格式');
  await press('添加演示文稿');
  const picker='.path-picker[open]';
  const address=ui(picker+' .path-picker-toolbar input');
  const entry=ui(picker+' .path-picker-row[data-path='+JSON.stringify(join(project,extraDeck))+']');
  await until(()=>evaluate('Boolean('+address+')'),'add file picker');
  await evaluate('(()=>{const box='+address+';box.value='+JSON.stringify(project)+';box.form.requestSubmit()})()');
  await until(()=>evaluate('Boolean('+entry+' && '+address+'.value==='+JSON.stringify(project)+' && '+ui(picker+' .path-picker-list[aria-busy=false]')+')'),'third deck available');
  await evaluate(entry+'.click()');
  await hit('add the third deck',picker+' .path-picker-accept:not(:disabled)');
  await until(async()=>(await list()).length===2,'two of three selected');
  assert.deepEqual(await list(),[photos,extraDeck]);
  const documents=host.runtime.tree.startById('mokrew.documents');
  const borrowed=documents.store.read().documents.find(entry=>entry.path===join(project,extraDeck));
  assert.ok(borrowed && documents.engines.has(borrowed.id));
  assert.deepEqual(await evaluate('Array.from('+ui(ctl('输出类型'))+'.options,o=>o.value)'),['pdf','scan','png','jpg','pictures']);
  await press('清空选择');assert.deepEqual(await list(),[]);
  await press(photos);await set(label(photos),'1');
  await set('输出类型','jpg');
  const [jpeg]=await work('jpeg',1);
  assert.equal(readFileSync(jpeg).subarray(0,3).toString('hex'),'ffd8ff');
  await set('输出类型','pdf');
  await set(label(photos),'1-2');
  await press('下一页');
  await until(()=>evaluate(ui(dialog+' .pptx-publish-viewer > .pptx-assembly-controls > span')+'.textContent.includes("2 / 2")'),'second page in preview');
  await press('上一页');
  const [repeated]=await work('repeat',1);
  assert.notEqual(first,repeated);
  checkPages(repeated);
  assert.match(sourceText[0],/Pressure gauge inspection/u);
  assert.match(sourceText[1],/Service archive/u);
  assert.deepEqual(textPages(repeated),sourceText);
  await hit('open the actual result',dialog+' .pptx-assembly-results .text-button');
  if(protection){
    await until(()=>evaluate('Boolean('+ui('.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page')+')'),'open the exported PDF in the real workbench');
  }else{
    const selected='.path-picker[open] .path-picker-row[aria-selected="true"][data-path='+JSON.stringify(repeated)+']';
    await until(()=>evaluate('Boolean('+ui(selected)+')'),'reveal the actual file in the output directory');
    await until(()=>evaluate('Boolean('+ui('.path-picker[open] .path-picker-accept[aria-label="复制路径"]')+')'),'copy the path without an installed PDF editor');
    await shot('publish-located-pdf');
    await hit('return to output','.path-picker[open] .path-picker-action[aria-label="取消"]');
    await press('取消');
  }
  await until(async()=>!documents.engines.has(borrowed.id),'output view released temporary presentation');
  for(const owner of Object.values(originals)) assert.ok(documents.engines.has(owner.id),'open tab lost its presentation');
  const lifetime={file:extraDeck,released:!documents.engines.has(borrowed.id),retained:Object.keys(originals)};
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'output-report.json'),JSON.stringify({originals,log,lifetime,protection},null,2)+'\n');
  passed(protection ? 'PPTX multi-presentation PDFs, protected copy, watermarks, scan quality, flat PPTX, batch images'
    : 'PPTX standalone multi-presentation PDFs, watermarks, scan quality, flat PPTX, batch images without the PDF editor');
}
