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
      await until(() => existsSync(path) && readFileSync(path).subarray(-32).includes(Buffer.from('%%EOF')), 'finish printing ' + label, 30_000);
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
      await until(() => existsSync(pdf) && readFileSync(pdf).subarray(-32).includes(Buffer.from('%%EOF')),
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
  const engine=join(process.cwd(),process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree','node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js');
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
      await until(()=>existsSync(pdf)&&readFileSync(pdf).subarray(-32).includes(Buffer.from('%%EOF')),'complete PDF',30000);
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
