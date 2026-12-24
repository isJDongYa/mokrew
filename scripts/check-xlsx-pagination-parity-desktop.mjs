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

const name = 'xlsx-60-north-basin-print-images.xlsx';
export const xlsxPaginationParityFixtures = [name];
const sheet = '.worksheet-grid:not([hidden])';
const cell = ref => `${sheet} td[data-cell="${ref}"]`;
const printTools = '.worksheet-print-controls';
const paper = '.worksheet-print .sheet-paper';
const field = printTools + ' input[type="number"]';
const modal = '.spreadsheet-print-preview[open]';
const modalPage = modal + ' .spreadsheet-print-page';
const toolbar = (root,label) => `${root} button[aria-label="${label}"]`;

export async function checkXlsxPaginationParity({ openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot,
  passed, hit, valueOf, resize, project, savedChecklistSamples, host, call, ui, tree, gridValue, pressEnter }) {
  const engine = join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime');
  const { createXlsxDocumentSession } = await import(pathToFileURL(join(engine,'session.js')).href);
  const { parsePdfDocumentModel } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/document/pdfDocumentModel.js')).href);
  const path = join(project,name);
  const original = readFileSync(path);
  const open = bytes => createXlsxDocumentSession(path,bytes);
  const native = open(original);
  const [fieldReport,dailyTotals] = native.ast().workbook.sheets;
  const report = page => native.readWorkbookView({view:'print',sheet:fieldReport.id,page});
  const totals = native.readWorkbookView({view:'print',sheet:dailyTotals.id,page:1});
  assert.equal(report(1).count,5);
  assert.equal(totals.count,1);
  const fieldSource = native.ast().worksheets.get(fieldReport.id);
  assert.deepEqual(fieldSource.rowBreaks.breaks.map(item => [item.position, item.manual]), [[9, true]]);
  assert.deepEqual(fieldSource.columnBreaks.breaks.map(item => [item.position, item.manual]), [[4, true]]);
  assert.equal(fieldSource.pageSetup.pageOrder, 'overThenDown');
  assert.deepEqual([1,2,3,4,5].map(page => report(page).gridStart),[
    {row:1,column:1},{row:1,column:5},{row:10,column:1},{row:10,column:5},{row:19,column:1},
  ]);
  assert.deepEqual(report(5).rows.map(row => row.index),[1,19,20,21,22,23,24,25,26]);
  assert.ok(report(1).width>report(1).height && totals.width<totals.height);
  await resize(1730,975);
  await openOffice(name,cell('B3'));
  const showPaper = () => hit('actual printed worksheet view',toolbar('.worksheet-grid-controls','打印预览'));
  const pageSelector = n => paper + '[data-document-page="' + n + '"] .sheet-paper-surface';
  const paint = async n => {
    await until(() => evaluate('Boolean(' + ui(field) + ')'),'paper navigation mounted');
    await valueOf(field,String(n));
    await until(() => evaluate('Boolean(' + ui(pageSelector(n)) + ') && '+ui(field)+'?.value === '+JSON.stringify(String(n))),
      'real page '+n+' mounted');
    return evaluate(`(() => {
      const element=${ui(pageSelector(n))};
      return { width:element.style.width,height:element.style.height,
        header:element.querySelector('[data-sheet-paper-heading="header"]')?.textContent.trim(),
        footer:element.querySelector('[data-sheet-paper-heading="footer"]')?.textContent.trim(),
        cells:[...element.querySelectorAll('td[title]')].map(item => [item.title,item.textContent.trim(),getComputedStyle(item).color]),
      };
    })()`);
  };
  const compareModes = async n => {
    await hit('continuous actual paper reading',toolbar(printTools,'连续查看'));
    const continuous = await paint(n);
    await shot('xlsx-82-continuous-paper-'+n);
    await hit('single actual paper reading',toolbar(printTools,'单页查看'));
    const single = await paint(n);
    assert.equal(await evaluate('document.querySelectorAll(' + JSON.stringify(paper) + ').length'),1);
    assert.deepEqual(continuous,single);
    return single;
  };
  await showPaper();
  const fifth = await compareModes(5);
  assert.deepEqual([...new Set(fifth.cells.map(([ref]) => Number(ref.match(/\d+$/u)?.[0])))],[1,19,20,21,22,23,24,25,26]);
  assert.ok(fifth.cells.some(([ref,value]) => ref==='B24' && value==='Upper sump'));
  assert.ok(fifth.cells.every(([ref]) => ref!=='B17' && ref!=='B18'));
  const second = await paint(2);
  const secondColumns = [...new Set(second.cells.map(([ref]) => ref.match(/^[A-Z]+/u)?.[0]))];
  assert.deepEqual(secondColumns, ['A', 'E', 'F', 'G', 'H']);
  const repeatedTitle = page => page.cells.find(([ref]) => ref === 'A1')?.[1];
  assert.ok(repeatedTitle(second));
  assert.equal(repeatedTitle(second), repeatedTitle(fifth));
  assert.equal(await evaluate(ui(paper + '[data-document-page="2"]') + '?.dataset.cell'), 'E1');
  await shot('xlsx-82-title-repeat-after-manual-break');
  passed('XLSX-R072', 'XLSX-R074', 'XLSX-R075', 'XLSX-R076');
  await hit('back to the edit grid',toolbar(printTools,'定位到该页网格')+':not(:disabled)');
  await hit('edit the workbook','button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'),'native editor exists');
  await gridValue('Daily totals','B4','25');
  await pressEnter('.worksheet-formula > input:first-child','B2');
  await until(() => evaluate('Boolean(' + ui(cell('B2')+'.worksheet-active-cell') + ')'),'actual total input selected');
  const id=await activeDocument();
  const prior=(await host.runtime.dispatch('document.status',{id})).revision;
  await pressEnter('.worksheet-formula-input','17');
  await until(async() => (await host.runtime.dispatch('document.status',{id})).revision>prior,'actual native total update');
  await gridValue('Daily totals','B4','30');
  await saveDocument();
  const saved=open(readFileSync(path));
  assert.deepEqual(saved.ast().parseDiagnostics,[]);
  assert.equal(saved.ast().worksheets.get(dailyTotals.id).cells.find(item=>item.reference==='B4').content.value,30);
  await reopenSavedOffice(name,cell('B3'));
  await gridValue('Daily totals','B4','30');
  await hit('edit the saved workbook','button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'),'saved workbook editor');
  await hit('open actual print command','.document-ribbon:not([hidden]) .office-file-menu');
  await hit('print saved workbook','[role=menuitem][aria-label="打印设置"]:not(:disabled)');
  await until(() => evaluate('Boolean(' + ui(toolbar(modal,'导出 PDF')+':not(:disabled)') + ')'),'active worksheet print plan is loaded');
  assert.equal(await evaluate('document.querySelectorAll(' + JSON.stringify(modalPage) + ').length'), 1);
  assert.equal(await evaluate(ui(modalPage + ' .sheet-paper-surface') + '?.dataset.sheet'), 'Daily totals');
  assert.equal(await evaluate(ui(modalPage + ' td[title="B4"]') + '?.textContent.trim()'), '30');
  passed('XLSX-R069');
  await valueOf(modal+' select[aria-label="打印范围"]','workbook');
  await until(() => evaluate('document.querySelectorAll('+JSON.stringify(modalPage)+').length===6 && Boolean('+
    ui(toolbar(modal,'导出 PDF')+':not(:disabled)')+')'),'all six mixed-format papers in native print stack');
  const stacked = await evaluate(`[...document.querySelectorAll(${JSON.stringify(modalPage+' .sheet-paper-surface')})].map(node=>({
    sheet:node.dataset.sheet,width:parseFloat(node.style.width),height:parseFloat(node.style.height),
    tail:node.querySelector('td[title="B4"]')?.textContent.trim(),
  }))`);
  assert.equal(stacked[0].sheet,'Field report');
  assert.equal(stacked.at(-1).sheet,'Daily totals');
  assert.equal(stacked.at(-1).tail,'30');
  assert.ok(stacked[0].width>stacked[0].height && stacked.at(-1).width<stacked.at(-1).height);
  const downloads=join(project,'paper-output');
  mkdirSync(downloads);
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:downloads});
  const pathPdf=join(downloads,name.replace(/\.xlsx$/u,'.pdf'));
  await hit('export all native sheets to PDF',toolbar(modal,'导出 PDF'));
  await until(() => existsSync(pathPdf),'true PDF artifact downloads',30000);
  const pdf=parsePdfDocumentModel(readFileSync(pathPdf));
  const pages=pdf.getPages();
  assert.equal(pages.length,6);
  const box=page => {
    const [left,top,right,bottom]=page.mediaBox;
    return {width:right-left,height:bottom-top};
  };
  assert.ok(pages.slice(0,5).every(page => box(page).width>box(page).height));
  assert.ok(box(pages.at(-1)).width<box(pages.at(-1)).height);
  const rendered=await host.runtime.dispatch('document.open',{path:pathPdf});
  const text=(await host.runtime.dispatch('document.preview',{id:rendered.id,view:'text'})).content.pages;
  assert.match(text[4].text,/Upper sump/u);
  assert.match(text[5].text,/Total checked/u);
  assert.match(text[5].text,/30/u);
  await shot('xlsx-82-saved-mixed-sheet-paper-stack');
  await call('Page.setDownloadBehavior',{behavior:'default'});
  if (savedChecklistSamples) {
    copyFileSync(path,join(savedChecklistSamples,'xlsx-82-print-parity-reopened.xlsx'));
    copyFileSync(pathPdf,join(savedChecklistSamples,'xlsx-82-mixed-orientation.pdf'));
  }
  passed('XLSX-V411','XLSX-V412','XLSX-V413','XLSX-V414');
}
