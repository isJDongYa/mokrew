import assert from 'node:assert/strict';
import {copyFileSync,existsSync,mkdirSync} from 'node:fs';
import {join} from 'node:path';

const fixture='pdf-84-tagged-and-ruled-table-conversion.pdf';
const converted=fixture.replace(/\.pdf$/u,'.xlsx');
export const pdfXlsxConversionFixtures=[fixture];

export async function checkPdfXlsxConversionDesktop({openOffice,activeDocument,host,until,evaluate,ui,project,call,hit,valueOf,waitForForm,
  shot,toggleMax,resize,passed,savedChecklistSamples,workspace},openTools) {
  const nativePdf='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const ribbon='.document-ribbon:not([hidden]) ';
  const modal='.pdf-xlsx-conversion[open]';
  const choose=modal+' select[aria-label="转换后的工作表"]';
  const cell=(row,column)=>modal+' [data-pdf-conversion-cell="'+row+':'+column+'"]';
  const contents=async(row,column)=>evaluate(ui(cell(row,column))+'?.textContent');
  const grid='.worksheet-grid td[data-cell="B3"] .worksheet-cell-text';
  await resize(1530,950);
  await openOffice(fixture,nativePdf);
  await hit('switch the PDF to native editing','button.document-mode[aria-label="编辑"]');
  if(openTools)await openTools('预览表格转 Excel');
  else {
    await hit('select the conversion ribbon',ribbon+'[role=tab][aria-label="转换"]');
    await hit('choose the PDF table conversion',ribbon+'button[aria-label="预览表格转 Excel"]');
  }
  await valueOf('.form-popover input[aria-label="转换页码范围"]','1-2');
  await hit('preview tables from both selected pages','.form-popover button[type=submit]');
  await waitForForm();
  await until(()=>contents(1,1),'mount the native Excel table preview');
  assert.equal(await contents(1,1),'Harbor manifest');
  assert.equal(await evaluate(ui(cell(1,1))+'.colSpan'),3);
  assert.equal(await evaluate(ui(cell(3,1))+'.rowSpan'),2);
  assert.equal(await contents(3,3),'0042');
  assert.equal(await contents(4,3),'=2+3');
  assert.equal(await evaluate(ui(cell(3,2))+'.hasAttribute("data-number")'),true);
  const options=await evaluate('Array.from('+ui(choose)+'.options,option=>option.textContent)');
  assert.deepEqual(options,['Table 1 · p1','Table 2 · p1']);
  await shot('pdf-84-tagged-table-merged-cells');
  await valueOf(choose,'1');
  assert.equal(await contents(2,1),'Skua');
  assert.equal(await contents(2,2),'5.25');
  assert.equal(await contents(3,3),'Low');
  await shot('pdf-84-vector-grid-second-native-worksheet');
  const saved=join(project,converted);
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:project});
  await hit('download the previewed native XLSX',modal+' button[aria-label="下载 XLSX"]');
  await until(()=>existsSync(saved),'save the converted workbook');
  await call('Page.setDownloadBehavior',{behavior:'default'});
  await hit('close conversion preview',modal+' button[aria-label="关闭"]');
  await toggleMax(false);
  await valueOf('select[aria-label="文件工作区"]',workspace.id);
  await openOffice(converted,grid);
  const {content:{workbook}}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'});
  assert.deepEqual(workbook.sheets.map(sheet=>sheet.name),options);
  assert.deepEqual(workbook.sheets[0].merges.map(range=>range.reference),['A1:C1','A3:A4']);
  assert.equal(await evaluate(ui(grid)+'.textContent'),'24');
  await shot('pdf-84-downloaded-native-xlsx-reopened');
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(saved,join(savedChecklistSamples,converted));
  }
  await toggleMax(false);
  passed('PDF-E214');
}
