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
import { copyFileSync, existsSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';

const name = 'xlsx-60-north-basin-print-images.xlsx';
export const xlsxPrintNavigationFixtures = [name];
const worksheet = '.worksheet-grid:not([hidden])';
const tabs = '.worksheet-print-controls:not([hidden])';
const viewport = '.worksheet-print:not([hidden])';
const modal = '.spreadsheet-print-preview[open]';
const papers = viewport + ' .sheet-paper';
const selector = (root, label) => `${root} button[aria-label="${label}"]`;
const grid = cell => `${worksheet} td[data-cell="${cell}"]`;
const nameBox = '.worksheet-formula > input:first-child';
const addressField = '.worksheet-print-controls input[type="number"]';
const picture = (page, section, position) => `${papers}[data-document-page="${page}"] [data-sheet-paper-heading="${section}"] [data-section="${position}"] img`;

export async function checkXlsxPrintNavigation({ openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
  hit, click, valueOf, resize, project, savedChecklistSamples, host, call, ui, gridValue, pressEnter, tree }) {
  const { createXlsxDocumentSession } = await import(pathToFileURL(join(tree, 'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
  const path = join(project, name);
  const source = readFileSync(path);
  const original = createXlsxDocumentSession(path, source);
  const sheet = original.ast().workbook.sheets[0];
  const view = request => original.readWorkbookView({ view: 'print', sheet: sheet.id, ...request });
  assert.deepEqual(original.ast().parseDiagnostics, []);
  const images = original.preview().workbook.sheets[0].printSettings.paperImages;
  const entries = images.map(image => [image.section, image.variant, image.position, image.identity, image.imagePartPath, image.width, image.height]);
  assert.deepEqual(entries, [
    ['footer', 'odd', 'center', '42', 'xl/media/lab-seal.png', 36, 16],
    ['header', 'first', 'right', 'RHF', 'xl/media/basin-station-mark.png', 36, 16],
  ]);
  assert.equal(view({ page: 1 }).headerSections.right.find(run => run.image)?.image.identity, 'RHF');
  assert.equal(view({ page: 2 }).footerSections.center.some(run => run.image), false);
  assert.equal(view({ page: 3 }).footerSections.center[0].image.identity, '42');
  assert.equal(view({ reference: 'C20' }).index, 5);
  assert.equal(view({ reference: 'G12' }).index, 4);
  assert.deepEqual(view({ page: 4 }).gridStart, { row: 10, column: 5 });
  const selection = view({ range: 'B2:C4', image: true });
  assert.deepEqual([selection.width, selection.height], [322,96]);
  assert.deepEqual(selection.rows.map(row => row.index), [2,3,4]);
  assert.deepEqual(selection.columns.map(col => col.index), [2,3]);
  assert.ok(Object.values(selection.padding).every(value => value === 0));

  await resize(1410, 565);
  await openOffice(name, grid('B3'));
  await pressEnter(nameBox, 'G12');
  await until(() => evaluate('Boolean(' + ui(grid('G12') + '.worksheet-active-cell') + ')'), 'selected G12 in the worksheet');
  await hit('open worksheet paper view', selector('.worksheet-grid-controls', '打印预览'));
  await until(() => evaluate(ui(addressField) + '?.value === "4"'), 'paper containing G12');
  await hit('fit paper to page', selector(tabs, '适合整页'));
  const sizes = () => evaluate(`(() => {
    const pane = ${ui(viewport)}, page = ${ui(papers + '[data-document-page="4"]')};
    const size = page?.getBoundingClientRect();
    return size && { width: size.width, height: size.height, available: pane.clientHeight };
  })()`);
  await until(async () => {
    const size = await sizes();
    return size && size.height + 16 <= size.available;
  }, 'entire fourth page fits vertically');
  const fitted = await sizes();
  await hit('fit paper to width', selector(tabs, '适合宽度'));
  const width = await sizes();
  assert.ok(width.width > fitted.width && width.height > width.available, JSON.stringify({ width, fitted }));
  await shot('xlsx-60-worksheet-paper-fit');
  await hit('return from page four to worksheet', selector(tabs, '定位到该页网格') + ':not(:disabled)');
  await until(() => evaluate('Boolean(' + ui(grid('E10') + '.worksheet-active-cell') + ')'), 'page four starts at E10 in the grid');

  const openPaperPage = async page => {
    await until(() => evaluate("Boolean(" + ui(addressField) + ")"), "paper page controls are mounted");
    await valueOf(addressField, String(page));
    const paper = papers + `[data-document-page="${page}"] .sheet-paper-surface`;
    await until(() => evaluate('Boolean(' + ui(paper) + ') && ' + ui(addressField) + '?.value === ' + JSON.stringify(String(page))), 'sheet paper ' + page);
    return paper;
  };
  await hit('open worksheet paper again', selector('.worksheet-grid-controls', '打印预览'));
  const pageAt = page => until(() => evaluate(
    ui(addressField) + '?.value === ' + JSON.stringify(String(page))
      + ' && Boolean(' + ui(papers + '[data-document-page="' + page + '"] .sheet-paper-surface') + ')',
  ), 'visible sheet paper ' + page);
  await openPaperPage(1);
  assert.equal(await evaluate(ui(addressField) + '.max'), String(view({ page: 1 }).count));
  assert.equal(await evaluate(ui(tabs + ' .pdf-total') + '?.textContent.trim()'), '/ 5');
  assert.equal(await evaluate(ui(selector(tabs, '上一页')) + '.disabled'), true);
  await hit('next page from the printed sheet toolbar', selector(tabs, '下一页') + ':not(:disabled)');
  await pageAt(2);
  await hit('previous page from the printed sheet toolbar', selector(tabs, '上一页') + ':not(:disabled)');
  await pageAt(1);
  await shot('xlsx-60-paper-toolbar-page-and-total');
  passed('XLSX-R064', 'XLSX-U002', 'XLSX-U003', 'XLSX-U006');

  await hit('use continuous printed worksheet viewing', selector(tabs, '连续查看'));
  assert.equal(await evaluate(ui(selector(tabs, '连续查看')) + '.getAttribute("aria-pressed")'), 'true');
  await pageAt(1);
  const firstCell = await evaluate(ui(papers + '[data-document-page="1"] td[title]') + '?.title');
  assert.ok(firstCell);
  await until(() => evaluate('!' + ui(papers + '[data-document-page="5"]')), 'offscreen sheet paper five remains unpainted');
  await evaluate(`(() => { const pane = ${ui(viewport)}; pane.scrollTop = pane.scrollHeight; })()`);
  await pageAt(5);
  assert.equal(await evaluate(ui(selector(tabs, '下一页')) + '.disabled'), true);
  const lastCells = await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(papers + '[data-document-page="5"] td[title]')}), cell => cell.title)`);
  const lastRow = view({ page: 5 }).rows.at(-1).index;
  assert.ok(lastCells.some(reference => Number(reference.match(/[0-9]+$/u)?.[0]) === lastRow));
  await shot('xlsx-60-continuous-last-page-virtualized');
  passed('XLSX-R063', 'XLSX-R084');
  await hit('use single-page printed worksheet viewing', selector(tabs, '单页查看'));
  await openPaperPage(1);
  await openPaperPage(5);
  assert.equal(await evaluate(ui(selector(tabs, '单页查看')) + '.getAttribute("aria-pressed")'), 'true');
  assert.equal(await evaluate('document.querySelectorAll(' + JSON.stringify(papers) + ').length'), 1);
  await shot('xlsx-60-last-page-address-single');
  passed('XLSX-U005', 'XLSX-V410');
  await hit('return to continuous printed worksheet viewing', selector(tabs, '连续查看'));
  await openPaperPage(1);
  const pixel = image => evaluate(`(() => {
    const image = ${ui(image)};
    if (!image?.complete || !image.naturalWidth) return null;
    const canvas = document.createElement('canvas');
    canvas.width = canvas.height = 16;
    const context = canvas.getContext('2d');
    context.drawImage(image,0,0);
    return [...context.getImageData(5,2,1,1).data];
  })()`);
  const firstMark = picture(1, 'header', 'right');
  await until(async () => Boolean(await pixel(firstMark)), 'rendered VML mark in first-page header');
  assert.deepEqual(await pixel(firstMark), [19,110,125,255]);
  await shot('xlsx-60-paper-header-vml');
  await openPaperPage(3);
  const seal = picture(3, 'footer', 'center');
  await until(async () => Boolean(await pixel(seal)), 'rendered DrawingML seal in odd-page footer');
  assert.deepEqual(await pixel(seal), [174,63,24,255]);
  await shot('xlsx-60-paper-footer-drawingml');
  await openPaperPage(2);
  assert.equal(await evaluate('Boolean(' + ui(papers + '[data-document-page="2"] img') + ')'), false);
  await hit('return to the worksheet from paper', selector(tabs, '定位到该页网格') + ':not(:disabled)');

  await hit('open worksheet editor', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'), 'editable native workbook');
  const setup='.sheet-page-setup[open]';
  const revision=async()=>(await host.runtime.dispatch('document.status',{id:await activeDocument()})).revision;
  const initial=await revision();
  await hit('page layout tools','.document-ribbon [data-office-tab="layout"]');
  await hit('open page settings',selector('.document-ribbon','页面设置')+':not(:disabled)');
  await hit('preview native header images',selector(setup,'页眉和页脚'));
  const variant=setup+' [aria-label="预览页"]';
  const switchBand=value=>evaluate(`(() => {
    const field=${ui(variant)};
    field.value=${JSON.stringify(value)};
    field.dispatchEvent(new Event('input',{bubbles:true}));
  })()`);
  const ready=()=>until(()=>evaluate(ui(setup+' .sheet-setup-page-number')+'?.textContent.includes("5 页")'),'five-page count in the setup preview');
  const img=(section,position)=>setup+' [data-sheet-paper-heading="'+section+'"] [data-section="'+position+'"] img';
  await switchBand('first');
  await ready();
  await until(async()=>Boolean(await pixel(img('header','right'))),'the first-page image in the settings preview');
  assert.deepEqual(await pixel(img('header','right')),[19,110,125,255]);
  await shot('L136-first');
  await switchBand('odd');
  await ready();
  await until(async()=>Boolean(await pixel(img('footer','center'))),'the odd-page footer image in the settings preview');
  assert.deepEqual(await pixel(img('footer','center')),[174,63,24,255]);
  await shot('L136-odd');
  await switchBand('even');
  await ready();
  assert.equal(await evaluate('Boolean('+ui(setup+' .sheet-setup-paper img')+')'),false);
  await evaluate(`(() => {
    const field=${ui(setup+' [aria-label="页眉 even"]')};
    field.value='Page &P / &N';
    field.dispatchEvent(new Event('input',{bubbles:true}));
  })()`);
  await ready();
  assert.equal(await evaluate(ui(setup+' [data-band=header]')+'.textContent'),'Page '+view({page:2}).number+' / 5');
  await shot('L136-even');
  await hit('cancel page settings',selector(setup,'取消'));
  assert.equal(await revision(),initial);
  passed('XLSX-L-136');
  await pressEnter(nameBox, 'C20');
  await until(() => evaluate('Boolean(' + ui(grid('C20') + '.worksheet-active-cell') + ')'), 'selected C20');
  const showPrint = async () => {
    await hit('workbook file menu', '.document-ribbon:not([hidden]) .office-file-menu');
    await hit('desktop print preview', '[role="menuitem"][aria-label="打印设置"]:not(:disabled)');
    await until(() => evaluate('Boolean(' + ui(selector(modal, '导出 PDF') + ':not(:disabled)') + ')'), 'physical print pages ready');
  };
  await showPrint();
  assert.equal(await evaluate(`(() => {
    const pane=${ui(modal + ' .office-print-sheets')};
    const page=pane.lastElementChild;
    return page?.dataset.cell === 'A19' && page.getBoundingClientRect().top < pane.getBoundingClientRect().bottom;
  })()`), true, 'print preview opened at the page for C20');
  await hit('return from print dialog to grid', selector(modal, '定位到该页网格'));
  await until(() => evaluate('Boolean(' + ui(grid('A19') + '.worksheet-active-cell') + ')'), 'selected A19 from current physical page');

  await pressEnter(nameBox, 'B2:C4');
  await showPrint();
  await valueOf(modal + ' select[aria-label="打印范围"]', 'selection');
  await until(() => evaluate('Boolean(' + ui(selector(modal, '导出选区图像') + ':not([hidden]):not(:disabled)') + ')'), 'selection image export enabled');
  const downloads = join(project, 'selected-ranges');
  mkdirSync(downloads);
  await call('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: downloads });
  const png = join(downloads, name.replace(/\.xlsx$/u, '-B2-C4.png'));
  await hit('export spreadsheet selection to PNG', selector(modal, '导出选区图像'));
  await until(() => existsSync(png), 'a native PNG selection downloads', 30_000);
  const rendered = await loadImage(readFileSync(png));
  const { content: exportedGeometry } = await host.runtime.dispatch('document.preview',
    { id: await activeDocument(), view: 'print', sheet: sheet.id, page: 1, range: 'B2:C4', image: true });
  const ratio = exportedGeometry.width / exportedGeometry.height;
  assert.ok(Math.abs(rendered.width / rendered.height - ratio) < .03,
    `PNG is ${rendered.width}×${rendered.height}, workbench's native selection is ${exportedGeometry.width}×${exportedGeometry.height}`);
  const canvas = createCanvas(rendered.width, rendered.height);
  const context = canvas.getContext('2d');
  context.drawImage(rendered, 0, 0);
  const data = context.getImageData(0,0,rendered.width,rendered.height).data;
  let ink = 0;
  for (let i = 0; i < data.length; i += 4) {
    if (data[i] < 120 && data[i+1] < 155 && data[i+2] < 180 && data[i+3] === 255) ink++;
  }
  assert.ok(ink > 150, 'PNG contains painted cell contents');
  await call('Page.setDownloadBehavior', { behavior: 'default' });
  await hit('close the print dialog', selector(modal, '关闭'));
  await pressEnter(nameBox, 'C3');
  await until(() => evaluate('Boolean(' + ui(grid('C3') + '.worksheet-active-cell') + ')'), 'selected editable C3');
  const id = await activeDocument();
  const before = (await host.runtime.dispatch('document.status', { id })).revision;
  await pressEnter('.worksheet-formula-input', '417');
  await until(async () => (await host.runtime.dispatch('document.status', { id })).revision > before, 'native cell update');
  await host.runtime.dispatch('document.command', { id, command: { kind: 'document.batch', commands: [
    { kind: 'sheet.setRowProperties', sheetId: sheet.id, row: 4, hidden: true },
    { kind: 'sheet.setColumnProperties', sheetId: sheet.id, min: 2, max: 2, hidden: true },
  ] } });
  await saveDocument();
  const writtenBytes = readFileSync(path);
  const written = createXlsxDocumentSession(path, writtenBytes);
  assert.deepEqual(written.ast().parseDiagnostics, []);
  assert.deepEqual(written.preview().workbook.sheets[0].printSettings.paperImages, images);
  assert.equal(written.ast().worksheets.get(sheet.id).cellPresentations.get('C3').displayValue, '417');
  assert.equal(written.ast().worksheets.get(sheet.id).rows.find(item => item.index === 4).hidden, true);
  assert.equal(written.ast().worksheets.get(sheet.id).columnRanges.find(item => item.min <= 2 && item.max >= 2).hidden, true);
  const a = unzipSync(source);
  const b = unzipSync(writtenBytes);
  for (const name of Object.keys(a).filter(name => /^(xl\/(drawings|media)\/|xl\/worksheets\/_rels\/)/u.test(name))) {
    assert.deepEqual(b[name], a[name], name);
  }
  await reopenSavedOffice(name, grid('C3'));
  await gridValue('Field report', 'C3', '417');
  const reopened = await activeDocument();
  const gridRevision = (await host.runtime.dispatch('document.status', { id: reopened })).revision;
  await hit('read media from the reopened workbook', selector('.worksheet-grid-controls', '打印预览'));
  const page = await openPaperPage(1);
  await until(() => evaluate(ui(page + ' td[title="C3"]') + '?.textContent.trim() === "417"'),
    'the actual printed paper agrees with the active native grid');
  const scene = await evaluate(`Array.from(${ui(page)}.querySelectorAll('td[title]'), cell => ({
    reference: cell.title, left: cell.getBoundingClientRect().left, right: cell.getBoundingClientRect().right,
    top: cell.getBoundingClientRect().top, bottom: cell.getBoundingClientRect().bottom
  }))`);
  assert.ok(scene.every(cell => !/^B\d+$/u.test(cell.reference) && !/^[A-Z]+4$/u.test(cell.reference)));
  const byRef = ref => scene.find(cell => cell.reference === ref);
  assert.ok(Math.abs(byRef('A3').right - byRef('C3').left) < 1, 'hidden column B takes no printed width');
  assert.ok(Math.abs(byRef('C3').bottom - byRef('C5').top) < 1, 'hidden row 4 takes no printed height');
  assert.equal((await host.runtime.dispatch('document.status', { id: reopened })).revision, gridRevision);
  await until(async () => Boolean(await pixel(firstMark)), 'reopened first-page VML graphic');
  assert.deepEqual(await pixel(firstMark), [19,110,125,255]);
  await shot('xlsx-60-reopened-grid-and-paper-snapshot');
  passed('XLSX-R065', 'XLSX-R071', 'XLSX-R413', 'XLSX-V409');
  if (savedChecklistSamples) {
    copyFileSync(path, join(savedChecklistSamples, 'xlsx-60-native-print-navigation-reopened.xlsx'));
    copyFileSync(png, join(savedChecklistSamples, 'xlsx-60-rendered-selection.png'));
  }
  passed('XLSX-P302','XLSX-R066','XLSX-R067','XLSX-R080','XLSX-R081','XLSX-E318');
}
