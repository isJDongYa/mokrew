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

const ledger='pdf-core-mokrew-k113-ledger-20261214-d2c1.pdf';
export const ledgerFixtures=[ledger];
export const checkLedger=ctx=>checkLayout(ctx,'continuous');
export const checkPerPage=ctx=>checkLayout(ctx,'pages');
export const checkSelected=ctx=>checkLayout(ctx,'selected');
async function checkLayout(ctx,layout){
  const {activeDocument,call,evaluate,hit,host,openOffice,project,resize,savedChecklistSamples:out,
    shot,toggleMax,ui,until,valueOf,workspace}=ctx;
  const {execFileSync}=await import('node:child_process');
  const {readFileSync,writeFileSync}=await import('node:fs');
  const {exposePdfRibbonCommand}=await import('./check-pdf-local-desktop.mjs');
  const file=layout==='continuous'?ledger:fixture;
  const source=join(project,file),before=readFileSync(source);
  const review='.pdf-table-review[open] ',modal='.pdf-xlsx-conversion[open] ';
  const field=name=>'.form-popover [aria-label="'+name+'"]';
  const sheets=modal+'select[aria-label="转换后的工作表"]';
  const cell=(r,c)=>modal+'[data-pdf-conversion-cell="'+r+':'+c+'"]';
  const act=name=>hit(name,awaitButton(name));
  function awaitButton(name){return '.document-ribbon button[aria-label="'+name+'"]'}
  await resize(1460,980);
  await openOffice(file,'canvas.pdf-page');
  await hit('edit','button.document-mode[aria-label="编辑"]');
  const id=await activeDocument();
  const status=()=>host.runtime.dispatch('document.status',{id});
  await until(async()=>(await status()).mode==='edit','editable PDF');
  const original=await status();
  if(layout==='selected'){
    await hit('edit tab','.document-ribbon [role=tab][aria-label="编辑"]');
    await hit('open table review',await exposePdfRibbonCommand(ctx,'识别并编辑表格'));
    const select=review+'select[aria-label="选择表格"]';
    await until(()=>evaluate(ui(select)+'?.options.length===2'),'show the two tables on the first page');
    await valueOf(select,'1');
    assert.match(await evaluate(ui(review+'.pdf-review-summary')+'.innerText'),/3 行/);
    await valueOf(select,'0');
    assert.match(await evaluate(ui(review+'.pdf-review-summary')+'.innerText'),/2 个合并格/);
    await shot('pdf-xlsx-table-only');
    if (!ctx.installedFormats.has('xlsx')) {
      const button = review + 'button[aria-label="导出选中表格为 XLSX"]';
      assert.ok(await evaluate(ui(button) + '?.disabled'));
      assert.match(await evaluate(ui(button) + '.title'), /XLSX/);
      await hit('close table review', review + 'button[aria-label="关闭"]');
      await hit('check the conversion ribbon', '.document-ribbon [role=tab][aria-label="转换"]');
      assert.ok(await evaluate(ui(awaitButton('预览表格转 Excel')) + '?.disabled'));
      await assert.rejects(host.runtime.dispatch('document.preview', {id, workspace:workspace.id,
        view:'pdf-xlsx-conversion', pages:[1]}), /文档引擎不可用/);
      assert.equal((await status()).revision, original.revision);
      assert.deepEqual(readFileSync(source), before);
      assert.ok(!existsSync(join(project, converted)));
      await shot('pdf-table-without-xlsx');
      console.log('Reviewed both tables. Both XLSX controls and conversion are unavailable without the spreadsheet engine.');
      return;
    }
    await hit('export only table one',review+'button[aria-label="导出选中表格为 XLSX"]:enabled');
  } else {
    await hit('convert tab','.document-ribbon [role=tab][aria-label="转换"]');
    await act('预览表格转 Excel');
    await valueOf(field('转换页码范围'),layout==='pages'?'1-2':'1-3');
    await valueOf(field('工作表组织'),layout);
    await hit('preview PDF worksheet split','.form-popover button[type=submit]');
  }
  const names=await until(()=>evaluate('('+ui(sheets)+' && Array.from('+ui(sheets)+'.options,s=>s.textContent))'),'worksheet names')
    .catch(async e=>{throw new Error(e.message+' '+await evaluate(ui('#notice')+'?.textContent'))});
  if(layout==='continuous'){
    assert.deepEqual(names,['Table 1 · p1–2','Table 2 · p3']);
    assert.equal(await evaluate(ui(cell(4,1))+'.textContent'),'00561');
    assert.equal(await evaluate(ui(cell(5,3))+'.textContent'),'147.75');
    assert.match(await evaluate(ui(modal+'.pdf-xlsx-continuation')+'.innerText'),/1 至 2 页续表.*1 行重复表头/);
    await shot('pdf-xlsx-continuation');
    await valueOf(sheets,'1');
    assert.equal(await evaluate(ui(cell(1,3))+'.textContent'),'Weight');
  }else{
    assert.deepEqual(names,[layout==='pages'?'Page 1':'Table 1 · p1']);
    assert.equal(await evaluate(ui(cell(1,1))+'.colSpan'),3);
    assert.equal(await evaluate(ui(cell(3,1))+'.rowSpan'),2);
    assert.equal(await evaluate(ui(cell(3,3))+'.textContent'),'0042');
    if(layout==='pages'){
      assert.match(await evaluate(ui(modal+'.pdf-xlsx-source-warnings')+'.innerText'),/第 2 页.*跳过/);
      assert.equal(await evaluate(ui(cell(7,1))+'.textContent'),'Skua');
    }else assert.doesNotMatch(await evaluate(ui(modal.trim())+'.innerText'),/Skua/);
  }
  await shot('pdf-xlsx-'+layout);
  const name=file.replace('.pdf','.xlsx'),result=join(project,name);
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:project});
  await hit('download assembled workbook',modal+'button[aria-label="下载 XLSX"]');
  await until(()=>existsSync(result)&&readFileSync(result).length>0,'save the XLSX');
  await call('Page.setDownloadBehavior',{behavior:'default'});
  copyFileSync(result,join(out,name));
  const oracle=execFileSync(process.env.MOKREW_PDF_PYTHON??'python3',['-c',`
from openpyxl import load_workbook
from sys import argv
import json
w=load_workbook(argv[1]); first=w.worksheets[0]
if argv[2]=="continuous":
 assert len(w.sheetnames)==2 and first.max_row==5 and first['A4'].value=="00561"
 assert first['A3'].value=="1234567890123456789" and first['C2'].value=="(42.50)"
 assert first['C4'].value=="19.00" and first['C5'].value==147.75
 assert w.worksheets[1]['C1'].value=="Weight"
else:
 assert set(map(str,first.merged_cells.ranges))=={"A1:C1","A3:A4"}
 assert first["C3"].value=="0042" and first["B3"].value==24 and first["C4"].data_type!="f"
 if argv[2]=="selected": assert first.max_row==4
 else: assert first.max_row==8 and first["A7"].value=="Skua"
print(json.dumps({sheet.title:list(sheet.values) for sheet in w},ensure_ascii=False))
`,result,layout]);
  writeFileSync(join(out,'workbook.json'),oracle);
  await hit('dismiss the converted grid',modal+'button[aria-label="关闭"]');
  if(layout==='selected')await hit('dismiss the table inspector',review+'button[aria-label="关闭"]');
  assert.deepEqual(await status(),original);
  assert.deepEqual(readFileSync(source),before);
  await toggleMax(false);
  await valueOf('select[aria-label="文件工作区"]',workspace.id);
  await openOffice(name,'.worksheet-grid td[data-cell="B3"]');
  const {content:{workbook}}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'});
  assert.deepEqual(workbook.sheets.map(s=>s.name),names);
  await shot('pdf-xlsx-'+layout+'-reopened');
}
