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
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
const name='arch07-X417-73b932fb.xlsx';
export const widthFixtures=[name];

export async function checkWidthRevisions({openOffice,reopenSavedOffice,saveDocument,activeDocument,host,project,tree,
    savedChecklistSamples,evaluate,ui,until,shot,click,hit,resize,pressEnter,valueOf,waitForForm}){
  const path=join(project,name), hash=data=>createHash('sha256').update(data).digest('hex');
  const build=hash(readFileSync(join(tree,'tree-lock.json'))),original=hash(readFileSync(path));
  const target='.worksheet-grid td[data-cell="E1"]';
  const snapshot=async()=> (await host.runtime.dispatch('document.preview',{
    id:await activeDocument(),view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:'workbook:sheet:1',cell:'E1'},
  })).content.xlsx.cell;
  const paint=()=>evaluate(`(()=>{const el=${ui(target)};return {width:el.getBoundingClientRect().width,
    display:el.querySelector('.worksheet-cell-text')?.textContent}})()`);
  const report={name,build,original,steps:[]};
  const record=async (label,condition)=>{
    await until(async()=>condition(await paint()),label);
    const value=await snapshot(),display=await paint();
    assert.equal(value.formula.text,'1/83');
    assert.equal(value.value,1/83);
    assert.ok(display.display && !display.display.includes('#'));
    const phase={label,...display,value:value.value,formula:value.formula,source:value.resultSource};
    report.steps.push(phase);console.log(label,phase.width,phase.display);
    writeFileSync(join(savedChecklistSamples,'width.json'),JSON.stringify(report,null,2)+'\n');
    await shot('width-'+label);
    return phase;
  };
  const command=async (title)=>hit(title,'.office-quick-actions button[aria-label="'+title+'"]:not(:disabled)');
  await resize(1620,940);
  await openOffice(name,'.worksheet-grid:not([hidden])');
  await hit('edit worksheet','button.document-mode[aria-label="编辑"]');
  await until(()=>evaluate('Boolean('+ui('.worksheet-formula-editing')+')'),'editing enabled');
  await hit('open home','.document-ribbon-tabs [role=tab][aria-label="开始"]');
  await pressEnter('.worksheet-formula > input:first-child','E1');
  await until(()=>evaluate('Boolean('+ui(target+'.worksheet-active-cell')+')'),'active E1');
  await pressEnter('.worksheet-formula-input','=1/83');
  await until(async()=> (await snapshot()).value===1/83,'full calculated value');
  const revision=(await host.runtime.dispatch('document.status',{id:await activeDocument()})).revision;
  await until(()=>evaluate(ui('.worksheet-grid:not([hidden])')+'?.dataset.documentRevision==='+JSON.stringify(String(revision))+
    ' && Boolean('+ui(target+' .worksheet-cell-text')+'?.textContent)'),'paint the committed value before reselecting E1');
  const width=async n=>{
    await pressEnter('.worksheet-formula > input:first-child','E1');
    await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell==="E1"'),'select E1');
    await until(()=>evaluate(ui('.worksheet-formula-input')+'.value==="=1/83"'),'formula stays in formula bar');
    await hit('column width','.document-ribbon [data-office-command="列宽"]:not(:disabled)');
    await valueOf('.form-popover [aria-label="字符数"]',String(n));
    await evaluate(ui('.form-popover form')+'.requestSubmit()');
    await waitForForm();
  };
  await width(30);
  const wide=await record('wide',v=>v.width>145 && v.display?.length>12);
  await width(7);
  const short=await record('narrow',v=>v.width<wide.width && v.display!==wide.display);
  assert.ok(short.display.length<wide.display.length);
  const same=prior=>v=>v.display===prior.display && v.width===prior.width;
  await command('撤销');await record('undo',same(wide));
  await command('重做');await record('redo',same(short));
  await saveDocument();
  const bytes=readFileSync(path),xml=strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  report.stored=xml.match(/<(?:\w+:)?c\b[^>]*r="E1".*?<\/(?:\w+:)?c>/su)[0];
  assert.ok(report.stored.includes('>1/83<'));
  assert.ok(report.stored.includes('>'+String(1/83)+'<'));
  report.output=hash(bytes);
  writeFileSync(join(savedChecklistSamples,name),bytes);
  await reopenSavedOffice(name,'.worksheet-grid:not([hidden])');
  if(!await evaluate('Boolean('+ui(target)+')')){
    await hit('edit reopened workbook','button.document-mode[aria-label="编辑"]');
    await until(()=>evaluate('Boolean('+ui('.worksheet-formula-editing')+')'),'reopened editing');
    await pressEnter('.worksheet-formula > input:first-child','E1');
    await until(()=>evaluate('Boolean('+ui(target)+')'),'reveal saved E1');
  }
  await record('cold',same(short));
}
