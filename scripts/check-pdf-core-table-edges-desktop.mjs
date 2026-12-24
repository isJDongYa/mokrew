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
import {copyFileSync,existsSync,readFileSync,writeFileSync} from 'node:fs';
import {execFileSync} from 'node:child_process';
import {join} from 'node:path';
import {owner,tool,page,stage,reader} from './check-pdf-core-metrics-desktop.mjs';
const name='pdf-core-mokrew-k115-table-boundaries-20261214-63a9.pdf';
const converted=name.replace(/\.pdf$/u,'.xlsx');
const real='pdf-core-mokrew-k222-public-forms-2d420cbb4123.pdf';
export const pdfCoreTableEdgesFixtures=[name,real];

export async function checkPdfCoreTableEdgesDesktop(ctx){
  const {openOffice,activeDocument,project,resize,saveDocument,reopenSavedOffice,savedChecklistSamples,
    evaluate,ui,hit,until,mouseClick,valueOf,call,shot,waitForForm,toggleMax,workspace}=ctx;
  await resize(1480,980);
  await owner(ctx);
  const file=join(project,name),original=readFileSync(file),directory=savedChecklistSamples??project;
  await openOffice(name,page(1));
  const query=async(scope,options={})=>(await tool(ctx,'document_read',{id:await activeDocument(),pdf:{scope,...options}})).content;
  const records={name};
  const table=page=>query('tables',{page});
  for(const n of [1,2,3,4,5,6,7,8]) records[n]=await table(n);
  assert.equal(records[1].items[4].text,'  ');
  assert.equal(records[1].items[7].text,'');
  assert.deepEqual(records[2].items.slice(3,5).map(c=>c.text),['ABC','123']);
  assert.equal(records[3].tableWarnings[0].text,'ABC123');
  assert.equal(records[4].items[3].text,'$9.90');
  assert.equal(records[5].tableWarnings[0].reason,'directory-leaders');
  assert.equal(records[6].tableWarnings[0].reason,'too-few-rows');
  assert.equal(records[7].items[5].widgets[0].role,'signature');
  const ribbon='.document-ribbon:not([hidden]) ';
  await valueOf(reader+' input[type=number]','7');
  await until(()=>evaluate('Boolean('+ui(page(7))+')'),'表单页可见');
  await hit('适应表单页',reader+' button[aria-label="适应整页"]');
  await hit('进入编辑','button.document-mode[aria-label="编辑"]');
  await hit('选择填写工具',ribbon+'[role=tab][aria-label="填写并签名"]');
  await hit('填写原表单',ribbon+'button[aria-label="填写字段"]:enabled');
  const input=stage(7)+' .pdf-page-widget input';
  const values=async()=>Object.fromEntries((await query('fields')).items.map(f=>[f.name,f.value??null]));
  const check=async value=>{
    const result=await values();
    return result.QtyField===value&&result.SignHere===null;
  };
  await until(()=>evaluate('!!'+ui(input)+'?.offsetWidth'),'mount the real quantity widget after switching to fill mode');
  await mouseClick(input);
  await until(()=>evaluate('document.activeElement==='+ui(input)),'聚焦 QtyField');
  await call('Input.insertText',{text:'16'});
  assert.ok(await check(''));
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Tab',code:'Tab',windowsVirtualKeyCode:9});
  await until(()=>check('16'),'只提交文本框');
  assert.deepEqual(readFileSync(file),original);
  for(const [label,value] of [['撤销',''],['重做','16']]){
    await hit(label,'.office-quick-actions button[aria-label="'+label+'"]:enabled');
    await until(()=>check(value),label+'后复核字段及空签名');
  }
  await shot('pdf-table-field-signature-and-paper');
  await saveDocument();
  await reopenSavedOffice(name,page(1));
  assert.ok(await check('16'));
  records.reopened=await table(7);
  assert.deepEqual(records.reopened.items.map(c=>c.text),records[7].items.map(c=>c.text));
  if(savedChecklistSamples)copyFileSync(file,join(directory,'field-desktop.pdf'));
  if(await evaluate('Boolean('+ui('button.document-mode[aria-label="编辑"]')+')'))
    await hit('编辑已保存副本','button.document-mode[aria-label="编辑"]');
  await hit('转换',ribbon+'[role=tab][aria-label="转换"]');
  const hasWorkbook = ctx.installedFormats.has('xlsx');
  if (!hasWorkbook) {
    assert.ok(await evaluate(ui(ribbon+'button[aria-label="预览表格转 Excel"]')+'?.disabled'));
    assert.ok(!existsSync(join(project, converted)));
    await shot('pdf-table-conversion-unavailable');
    await toggleMax(false);
  } else {
    await hit('选择表格转 Excel',ribbon+'button[aria-label="预览表格转 Excel"]');
    await valueOf('.form-popover input[aria-label="转换页码范围"]','8');
    await valueOf('.form-popover select[aria-label="单元格数值"]','calculate');
    await hit('预览数值表与原文表','.form-popover button[type=submit]');
    await waitForForm();
    const modal='.pdf-xlsx-conversion[open]';
    const cell=async key=>evaluate(ui(modal+' [data-pdf-conversion-cell="'+key+'"]')+'?.textContent');
    await until(()=>cell('2:1'),'预览实际工作簿');
    assert.equal(await cell('2:1'),'000001');
    assert.equal(await cell('2:2'),'-27.5');
    assert.equal(await cell('2:3'),'=2+3');
    assert.equal(await cell('3:1'),'123456789012345678');
    await valueOf(modal+' select','1');
    assert.equal(await cell('2:2'),'-27.50');
    await shot('pdf-table-source-sheet');
    const saved=join(project,converted);
    await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:project});
    try {
      await hit('下载表格',modal+' button[aria-label="下载 XLSX"]');
      await until(()=>existsSync(saved),'转换结果写入新工作簿');
    } finally {await call('Page.setDownloadBehavior',{behavior:'default'})}
    await hit('关闭预览',modal+' button[aria-label="关闭"]');
    if(savedChecklistSamples)copyFileSync(saved,join(directory,converted));
    records.workbook=JSON.parse(execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON??'python3',['-c',`import openpyxl,sys,json
wb=openpyxl.load_workbook(sys.argv[1])
a,b=wb.worksheets
assert a['B2'].value+a['B3'].value==-9.25 and b['B2'].value=='-27.50'
for w in [a,b]:
 assert all(c.data_type!='f' for row in w.rows for c in row)
 assert w['C2'].value=='=2+3' and w['C3'].value=='+SUM(1,2)\\n2026-12-14'
 assert w['A2'].value=='000001' and w['A3'].value=='123456789012345678'
print(json.dumps([list(s.values) for s in wb]))`,saved],{encoding:'utf8'}));
    await toggleMax(false);
    await valueOf('select[aria-label="文件工作区"]',workspace.id);
    await openOffice(converted,'.worksheet-grid td[data-cell="B2"] .worksheet-cell-text');
    await shot('pdf-table-reopened-numbers');
    await toggleMax(false);
  }
  await owner(ctx);
  await openOffice(real,page(1));
  await valueOf(reader+' input[type=number]','3');
  await until(()=>evaluate('Boolean('+ui(page(3))+')'),'真实业务文件第三页');
  records.published=await table(3);
  assert.equal(records.published.items.length,12);
  assert.ok(records.published.items.every(c=>c.geometrySource==='ruled'&&c.textRect));
  await shot('pdf-table-physical-and-tagged');
  writeFileSync(join(directory,'table-edges.json'),JSON.stringify(records));
  console.log('PDF-K-111–115/118/120/204 paper, signature, split, form, W-9 verified.',
    hasWorkbook ? 'XLSX converted and reopened.' : 'XLSX conversion unavailable in this installation.');
}
