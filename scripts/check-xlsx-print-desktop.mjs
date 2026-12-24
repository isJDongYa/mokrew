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
import { finishedOutput, printedPages } from './print-download.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const name = 'xlsx-49-north-basin-print-register.xlsx';
export const xlsxPrintFixtures = [name];
const sheetGrid = '.worksheet-grid td[data-cell="B3"]';
const preview = '.spreadsheet-print-preview';
const paper = preview + ' .sheet-paper-surface';
const operation = label => `.document-ribbon [data-office-command=${JSON.stringify(label)}]:not(:disabled)`;
const menu = label => `[role^=menuitem][aria-label=${JSON.stringify(label)}]:not(:disabled)`;
const editor = 'dialog.sheet-page-setup[open]';

export async function checkXlsxPrint({ openOffice, reopenSavedOffice, activeDocument, saveDocument, evaluate, until, shot, passed,
  hit, click, valueOf, resize, project, savedChecklistSamples, host, ui, waitForForm, pressEnter, call, tree, installedFormats }) {
  const inspectPrint = async path => {
    const independent = await printedPages(readFileSync(path));
    if (!installedFormats.has('pdf')) return independent;
    const document = await host.runtime.dispatch('document.open',{path});
    const result = await host.runtime.dispatch('document.preview',{id:document.id,view:'text'});
    assert.equal(result.content.pages.length,independent.length);
    return result.content.pages;
  };
  const nativeEngine = join(tree, 'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
  const { createXlsxDocumentSession } = await import(pathToFileURL(nativeEngine).href);
  const file = join(project, name);
  const source = readFileSync(file);
  const read = () => createXlsxDocumentSession(file, readFileSync(file));
  const original = read();
  const worksheet = original.ast().workbook.sheets[0];
  const sheetId = worksheet.id;
  const options = session => session.ast().worksheets.get(sheetId);
  const f = index => original.readWorkbookView({ view: 'print', sheet: sheetId, page: index });
  assert.deepEqual(original.ast().parseDiagnostics, []);
  assert.deepEqual(original.ast().workbook.definedNames.map(entry => [entry.type, entry.formula]), [
    ['printArea', "'Field report'!$A$1:$H$16,'Field report'!$A$19:$D$26"], ['printTitles', "'Field report'!$1:$1,'Field report'!$A:$A"],
  ]);
  const settings = options(original);
  assert.deepEqual([settings.rowBreaks.breaks[0].position, settings.columnBreaks.breaks[0].position], [9, 4]);
  assert.equal(settings.rowBreaks.breaks[0].manual && settings.columnBreaks.breaks[0].manual, true);
  const start = settings.pageSetup;
  assert.deepEqual([start.paperSize, start.orientation, start.scale, start.fitToWidth, start.fitToHeight, start.pageOrder,
    start.firstPageNumber, start.useFirstPageNumber, start.blackAndWhite, start.draft], [9,'landscape',83,2,3,'overThenDown',7,true,true,true]);
  assert.deepEqual(settings.pageMargins, { top: .65, bottom: .75, left: .6, right: .6, header: .25, footer: .3 });
  const printerPath = start.printerSettingsPartPath;
  assert.equal(printerPath, 'xl/printerSettings/printerSettings1.bin');
  const rawPrinter = unzipSync(source)[printerPath];
  assert.equal(rawPrinter.byteLength, 220);
  assert.match(Buffer.from(rawPrinter).toString('utf16le'), /^North Basin A4/u);
  assert.equal(f(1).count, 5);
  assert.deepEqual([1,2,3,4,5].map(index => f(index).number), [7,8,9,10,11]);
  assert.deepEqual(f(2).columns.map(col => col.index), [1,5,6,7,8]);
  assert.deepEqual(f(3).rows.map(row => row.index), [1,10,11,12,13,14,15,16]);
  assert.deepEqual(f(5).rows.map(row => row.index), [1,19,20,21,22,23,24,25,26]);
  assert.equal(f(1).gridLines && f(1).headings && f(1).monochrome, true);

  await resize(2240, 1140);
  await openOffice(name, sheetGrid);
  await hit('print editor', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'), 'the editable workbook is painted');
  const showPrint = async () => {
    await hit('workbook file menu', '.document-ribbon:not([hidden]) .office-file-menu');
    await hit('actual spreadsheet print dialog', menu('打印设置'));
    await until(() => evaluate('Boolean(' + ui(preview + ' button[aria-label="导出 PDF"]:not(:disabled)') + ')'), 'all requested sheets are painted');
  };
  const selectScope = async (scope, predicate) => {
    await valueOf(preview + ' select[aria-label="打印范围"]', scope);
    await until(() => evaluate(`Boolean(${ui(preview + ' button[aria-label="导出 PDF"]:not(:disabled)')}) && (${predicate})`), scope + ' print scope');
  };
  const sheets = index => preview + ' .spreadsheet-print-page:nth-child(' + index + ') .sheet-paper-surface';
  const countPages = () => evaluate('document.querySelectorAll(' + JSON.stringify(paper) + ').length');
  const zone = (index, which, position) => sheets(index) + ` [data-sheet-paper-heading="${which}"] [data-section="${position}"]`;
  const visibleText = selector => evaluate(ui(selector) + '?.textContent');
  const close = async () => { await hit('close print preview', preview + ' button[aria-label="关闭"]'); };
  const select = async range => {
    await pressEnter('.worksheet-formula > input:first-child', range);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  };
  // The name box reports the current anchor during navigation. Read the actual
  // selected cells and keyboard owner, both before and after the modal.
  const selectedCells=()=>evaluate(`[...document.querySelectorAll('.worksheet-grid td[aria-selected="true"]')].map(td=>td.dataset.cell)`);
  const nameBox=()=>evaluate(ui('.worksheet-formula > input:first-child')+'.value');
  const renderPages=()=>evaluate(`[...document.querySelectorAll(${JSON.stringify(paper)})].map(page=>({
    width:page.offsetWidth,height:page.offsetHeight,
    cells:[...page.querySelectorAll('td[title]')].map(td=>[td.title,td.textContent,td.offsetWidth,td.offsetHeight])
  }))`);
  const scroll=()=>evaluate(ui('.worksheet-grid .worksheet-scroll')+'.scrollTop');
  const printSheet=async label=>{
    const directory=join(project,'printed-'+label);
    mkdirSync(directory);
    const file=join(directory,name.replace(/\.xlsx$/u,'.pdf'));
    await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:directory});
    await hit('export the printed area at '+label,preview+' button[aria-label="导出 PDF"]');
    await until(()=>finishedOutput(file),'worksheet PDF at '+label,30000);
    const pages = await inspectPrint(file);
    assert.equal(pages.length,5);
    if(savedChecklistSamples)copyFileSync(file,join(savedChecklistSamples,'worksheet-'+label+'.pdf'));
    return pages.map(page=>page.text);
  };
  await evaluate('(()=>{let items=[];Object.defineProperty(navigator,"clipboard",{configurable:true,value:{write:async rows=>{items=rows},read:async()=>items}})})()');
  await select('B2:C4');
  const initialOwner=await nameBox();
  assert.equal(initialOwner,'B2');
  const initialSelection=await selectedCells();
  assert.deepEqual(initialSelection,['B2','C2','B3','C3','B4','C4']);
  const initialScroll=await scroll();
  const workbookId = await activeDocument();
  const baseline = await host.runtime.dispatch('document.status',{id:workbookId});
  const copy = '.worksheet-grid .worksheet-copy-outline';
  const modifier = process.platform==='darwin' ? 4 : 2;
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:'c',code:'KeyC',windowsVirtualKeyCode:67,modifiers:modifier});
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:'c',code:'KeyC',windowsVirtualKeyCode:67,modifiers:modifier});
  await until(()=>evaluate('Boolean('+ui(copy)+')'),'native copy marks are present before entering print preview');
  await showPrint();
  assert.equal(await evaluate('Boolean('+ui(preview+' :is(.worksheet-copy-outline,.worksheet-active-cell,.worksheet-paste-options,[data-sheet-difference],[data-sheet-reference-color])')+')'),false);
  assert.equal(await countPages(), 5);
  assert.equal(await evaluate(`(() => { const node = ${ui(sheets(1))}; const box = node.getBoundingClientRect();
    return Math.abs(box.width / box.height - ${f(1).width / f(1).height}) < .01 && box.height > 400; })()`), true, 'whole landscape sheets retain their physical aspect ratio in the preview stack');
  assert.equal(await evaluate(ui(sheets(1)) + '.dataset.pageNumber'), '7');
  assert.equal(await visibleText(zone(1, 'header', 'center')), 'Survey cover');
  assert.equal(await visibleText(zone(1, 'footer', 'right')), 'Approved');
  assert.equal(await visibleText(zone(2, 'header', 'left')), 'West section');
  assert.equal(await visibleText(zone(2, 'footer', 'center')), 'Page 8');
  assert.equal(await visibleText(zone(3, 'header', 'center')), 'Inspection log');
  assert.equal(await visibleText(zone(3, 'footer', 'right')), 'Receiving');
  assert.equal(await evaluate('getComputedStyle(' + ui(zone(1, 'header', 'center') + ' span') + ').fontWeight'), '700');
  assert.equal(await evaluate(ui(sheets(1) + ' table') + '.dataset.lines'), 'true');
  assert.equal(await evaluate(ui(sheets(1)) + '.dataset.monochrome'), 'true');
  assert.equal(await evaluate('getComputedStyle(' + ui(zone(1, 'header', 'left') + ' span:last-child') + ').color'), 'rgb(64, 64, 64)');
  await shot('xlsx-49-authored-print-layout');
  const originalPages=await renderPages();
  const originalPdf=await printSheet('top');
  await selectScope('workbook', 'document.querySelectorAll(' + JSON.stringify(paper) + ').length === 6');
  assert.equal(await visibleText(paper + '[data-sheet="Daily totals"] td[title="B4"]'), '25');
  const allDownloads = join(project,'printed-workbook-output');
  mkdirSync(allDownloads);
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:allDownloads});
  const allPdf = join(allDownloads,name.replace(/\.xlsx$/u,'.pdf'));
  await hit('export the actual six-page workbook PDF',preview+' button[aria-label="导出 PDF"]');
  await until(()=>finishedOutput(allPdf),'whole workbook PDF downloads',30_000);
  const printed = await inspectPrint(allPdf);
  assert.equal(printed.length,6);
  assert.match(printed[0].text,/Survey cover/u);
  assert.match(printed[5].text,/25/u);
  if (savedChecklistSamples) copyFileSync(allPdf,join(savedChecklistSamples,'xlsx-visual-118-whole-workbook.pdf'));
  await selectScope('selection', 'document.querySelectorAll(' + JSON.stringify(paper) + ').length === 1');
  assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(paper + ' td[title]')}), td => td.title)`), ['B2','C2','B3','C3','B4','C4']);
  const downloads = join(project, 'printed-output');
  mkdirSync(downloads);
  await call('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: downloads });
  const pdf = join(downloads, name.replace(/\.xlsx$/u, '.pdf'));
  await hit('export the same preview to PDF', preview + ' button[aria-label="导出 PDF"]');
  await until(() => finishedOutput(pdf), 'spreadsheet PDF has downloaded', 30000);
  if (savedChecklistSamples) copyFileSync(pdf, join(savedChecklistSamples, 'xlsx-49-rendered-selection.pdf'));
  const exportedPages = await inspectPrint(pdf);
  assert.equal(exportedPages.length, 1);
  const pdfText = exportedPages[0].text;
  assert.match(pdfText, /Survey cover/u);
  assert.match(pdfText, /Upper sump/u);
  assert.doesNotMatch(pdfText, /North basin spring survey/u);
  await call('Page.setDownloadBehavior', { behavior: 'default' });
  await close();
  await until(()=>evaluate('document.activeElement === '+ui('.worksheet-grid .worksheet-cell-input')),
    'closing print restores keyboard focus to the grid');
  assert.equal(await nameBox(),initialOwner);
  assert.deepEqual(await selectedCells(),initialSelection);
  await evaluate(ui('.worksheet-grid .worksheet-scroll')+'.scrollTop += 420');
  await until(async()=>await scroll()>initialScroll+160,'scroll the data away from the paper origin');
  const laterScroll=await scroll();
  await showPrint();
  const laterPages=await renderPages();
  assert.deepEqual(laterPages,originalPages);
  const laterPdf=await printSheet('scrolled');
  assert.deepEqual(laterPdf,originalPdf);
  await call('Page.setDownloadBehavior',{behavior:'default'});
  await close();
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'scroll-pages.json'),JSON.stringify({
    initialOwner,initialSelection,initialScroll,laterScroll,originalPages,laterPages,originalPdf,laterPdf,
  },null,2));
  assert.equal((await host.runtime.dispatch('document.status',{id:workbookId})).revision,baseline.revision);

  await hit('page layout ribbon', '.document-ribbon-tabs [role=tab][data-office-tab="layout"]');
  const projection = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' })).content.workbook.sheets[0];
  const mutate = async (caption, action, verify) => {
    const id = await activeDocument();
    const before = (await host.runtime.dispatch('document.status', { id })).revision;
    await action();
    await until(async () => (await host.runtime.dispatch('document.status', { id })).revision > before && verify(await projection()), caption);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  };
  const command = (caption, verify) => mutate(caption, () => hit(caption, operation(caption)), verify);
  const choose = (caption, item, verify) => mutate(caption + ' ' + item, async () => {
    await until(async () => {
      if (await evaluate('Boolean(' + ui(menu(item)) + ')')) return true;
      await evaluate(`if (!${ui('[role=menu]')}) ${ui(operation(caption))}?.click()`);
      return false;
    }, caption + ' menu item ' + item).catch(async cause => {
      const state = await evaluate(`({
        names: [...document.querySelectorAll('[role=menuitem]')].map(element => [element.getAttribute('aria-label'), element.disabled]),
        active: [...document.querySelectorAll('.worksheet-active-cell')].map(cell => cell.dataset.cell),
        field: ${ui('.worksheet-formula > input:first-child')}?.value,
      })`);
      throw new Error(cause.message + ' ' + JSON.stringify(state), { cause });
    });
    await hit(item, menu(item));
  }, verify);
  const form = (caption, values, verify) => mutate(caption, async () => {
    await hit(caption, operation(caption));
    await until(()=>evaluate('Boolean('+ui(editor)+')'),caption+' page setup');
    for (const [label, value] of Object.entries(values)) {
      const selector=editor+' [aria-label='+JSON.stringify(label)+']';
      await valueOf(selector, value);
      await evaluate(ui(selector)+'.dispatchEvent(new Event("input",{bubbles:true}))');
    }
    await evaluate(ui(editor + ' form') + '.requestSubmit()');
    await until(()=>evaluate('!'+ui(editor)),caption+' close');
  }, verify);
  await choose('打印区域', '取消打印区域', data => !data.printArea);
  await select('A1:G20');
  await choose('打印区域', '设置打印区域', data => data.printArea === "'Field report'!$A$1:$G$20");
  await form('打印标题', { 顶端标题行:'$1:$2',左端标题列:'$A:$B' }, data => data.printTitles === "'Field report'!$1:$2,'Field report'!$A:$B");
  const breakPositions = (data, axis) => data.printSettings[axis + 'Breaks'].breaks.map(item => item.position);
  await select('F11');
  await choose('分页和区域选项', '插入行分页符', data => breakPositions(data, 'row').join(',') === '9,10');
  await choose('分页和区域选项', '插入列分页符', data => breakPositions(data, 'column').join(',') === '4,5');
  await select('F11');
  await choose('分页和区域选项', '移除行分页符', data => breakPositions(data, 'row').join(',') === '9'
    && breakPositions(data, 'column').join(',') === '4,5');
  await form('纸张大小', {纸张大小:'8'}, data => data.printSettings.pageSetup.paperSize === 8);
  await choose('纸张方向','纵向', data => data.printSettings.pageSetup.orientation === 'portrait');
  await form('页面设置', { '左 (cm)':'1.397', '下 (cm)':'2.0828' }, data => Math.abs(data.printSettings.margins.left - .55)<1e-10 && Math.abs(data.printSettings.margins.bottom - .82)<1e-10);
  await form('页眉和页脚', { 预览页:'first', '页眉 first':'&LNorth basin&C&"Arial,Bold"Revised cover&R&P' }, data => data.printSettings.headerFooter.firstHeader.raw.includes('Revised cover'));
  await form('页眉和页脚', { 预览页:'even', '页脚 even':'&LVerified&CPage &P+2&RShift lead' }, data => data.printSettings.headerFooter.evenFooter.raw.includes('Shift lead'));
  await command('打印网格线', data => data.printSettings.options.gridLines === false);
  await command('打印行号列标', data => data.printSettings.options.headings === false);
  await form('页面设置', { 缩放方式:'fit', 横向页数:'1', 纵向页数:'2' }, data => data.fitToPage && data.printSettings.pageSetup.fitToWidth === 1 && data.printSettings.pageSetup.fitToHeight === 2);
  await showPrint();
  assert.ok((await countPages()) <= 2, 'fitting reduces the paper stack to the requested height');
  assert.ok(await visibleText(sheets(1) + ' td[title="G1"]'), 'the rightmost selected column fits on the first horizontal page');
  await close();
  await saveDocument();
  const fitted = read();
  assert.equal(options(fitted).properties.fitToPage, true);
  assert.deepEqual([options(fitted).pageSetup.fitToWidth, options(fitted).pageSetup.fitToHeight], [1, 2]);
  assert.ok(fitted.readWorkbookView({ view: 'print', sheet: sheetId, page: 1 }).count <= 2);
  if (savedChecklistSamples) copyFileSync(file, join(savedChecklistSamples, 'xlsx-49-fitted-print-roundtrip.xlsx'));
  await form('页面设置', { 缩放方式:'scale', '打印比例 (%)':'91' }, data => !data.fitToPage && data.printSettings.pageSetup.scale === 91);
  await choose('打印顺序', '先纵向后横向', data => data.printSettings.pageSetup.pageOrder === 'downThenOver');
  await hit('undo the native print order change','.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await until(async()=>(await projection()).printSettings.pageSetup.pageOrder==='overThenDown','undo restores the format-defined print order');
  await hit('redo the native print order change','.office-quick-actions button[aria-label="重做"]:not(:disabled)');
  await until(async()=>(await projection()).printSettings.pageSetup.pageOrder==='downThenOver','redo restores the selected print order');
  await saveDocument();

  const after = read();
  assert.deepEqual(after.ast().parseDiagnostics, []);
  const revision = options(after);
  assert.deepEqual(revision.rowBreaks.breaks.map(item => item.position), [9]);
  assert.deepEqual(revision.columnBreaks.breaks.map(item => item.position), [4, 5]);
  assert.deepEqual([revision.pageSetup.fitToWidth, revision.pageSetup.fitToHeight, revision.pageSetup.scale, revision.pageSetup.pageOrder], [1,2,91,'downThenOver']);
  assert.equal(revision.pageSetup.printerSettingsPartPath, printerPath);
  const written = unzipSync(readFileSync(file));
  for (const file of [printerPath, 'xl/worksheets/_rels/sheet1.xml.rels', 'xl/worksheets/sheet2.xml', 'xl/styles.xml', '[Content_Types].xml']) {
    assert.deepEqual(written[file], unzipSync(source)[file], file);
  }
  const native = createXlsxDocumentSession(file, source);
  const change = native.apply({ kind: 'sheet.setPrintSettings', sheetId, pageSetup: { orientation:'portrait' } });
  assert.deepEqual(change.changedNodeIds, [`xlsx:worksheet:${sheetId}:print`]);
  assert.equal(createXlsxDocumentSession(file, native.save()).ast().worksheets.get(sheetId).pageSetup.orientation, 'portrait');
  await reopenSavedOffice(name, sheetGrid);
  await hit('reopened print editor', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'), 'the reopened workbook editor is painted');
  await showPrint();
  assert.equal(await visibleText(zone(1, 'header', 'center')), 'Revised cover');
  assert.equal(await visibleText(zone(2, 'footer', 'right')), 'Shift lead');
  assert.equal(await visibleText(zone(2, 'footer', 'center')), 'Page 10');
  assert.equal(await evaluate(ui(sheets(1) + ' table') + '.dataset.lines'), 'false');
  assert.equal(await evaluate('Boolean(' + ui(sheets(1) + ' thead') + ')'), false);
  assert.equal(await evaluate(ui(sheets(1)) + '.style.width'), '1122.52px');
  await shot('xlsx-49-print-settings-reopened');
  await close();
  if (savedChecklistSamples) copyFileSync(file, join(savedChecklistSamples, 'xlsx-49-native-print-roundtrip.xlsx'));
  console.log('XLSX-118 XLSX-UI-030: worksheet, selection and whole workbook PDF scope, native print order and history, clean output and restored grid checked.');
  passed(...[288,289,290,291,292,293,294,295,296,297,298,299,300,301,303,304,305,306].map(id => 'XLSX-P' + id),
    ...[297,298,299,300,301,302,304,305,306,307,308,309,310,311,312,313,314,315,316,317].map(id => 'XLSX-E' + id),
    'XLSX-R068', 'XLSX-R070', 'XLSX-R077', 'XLSX-R078', 'XLSX-R079');
}
