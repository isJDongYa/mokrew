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
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
import {collectWordPrint,checkPrintedSheets} from './check-docx-print-parity-desktop.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';
import {fixture,name,title,expected,results,header} from './docx-running-reference.mjs';
export const files=[name];
export async function checkRunningReference(c){
  const file=join(c.project,name),copy=assertTestCopy(c.project,name);
  assert.ok(copy.hash.startsWith('a87c042b7a22'));
  const seed=fixture(readFileSync(file));writeFileSync(file,seed);
  const d=localDocxDriver(c),evidence={source:copy.hash,steps:[]};
  const selector='.document-body .office-page[data-document-page]:not(.word-measure):not([hidden]) > header';
  const same=(a,b)=>JSON.stringify(a)===JSON.stringify(b);
  const inspect=async(step,label,cache)=>{
    const target=expected(label);
    const text=await c.until(async()=>{
      const text=await c.evaluate('Array.from(document.querySelectorAll('+JSON.stringify(selector)+'),n=>n.textContent)');
      if(same(text,target)&&same(results(await d.word()),cache))return text;
    },step+' matching headers and body');
    const status=await d.status();
    evidence.steps.push({step,label,text,cache,cursor:status.cursor,id:status.id,revision:status.revision});
    d.record('running-reference',null,evidence);await c.shot('running-'+step);
  };
  await c.resize(1650,1090);await c.evaluate('('+collectWordPrint.toString()+')()');
  await d.scenario(name);
  const old=Array(4).fill('OLD'),current=['Arrow','Birch','Birch','Delta'];
  await inspect('original','Bridge',old);
  const target='.document-body .office-page p[data-paragraph="'+title+'"]';
  assert.equal(await d.select(target,target,0,6),'Bridge');
  await d.typing('Birch');await inspect('rename','Birch',old);
  await d.history('撤销');await inspect('undo-title','Bridge',old);
  await d.history('重做');await inspect('redo-title','Birch',old);
  await c.mouseClick('.document-ribbon:not([hidden]) [role=tab][aria-label="引用"]');
  await d.command('更新所有正文域');await inspect('refresh','Birch',current);
  await d.history('撤销');await inspect('undo-update','Birch',old);
  await d.history('重做');await inspect('redo-update','Birch',current);
  await c.hit('print document with running headings','.document-ribbon:not([hidden]) button[aria-label="打印预览"]');
  const pdf=await checkPrintedSheets(c,'running-reference',evidence,[[1],[2],[3],[4],[5]]);
  for(const [i,item] of pdf.items.entries()){
    const value=item.text.map(t=>t.s).join('').replaceAll(' ','');
    assert.ok(value.includes(expected('Birch')[i]),value);
    assert.ok(!value.includes('Bridge'));
  }
  await c.hit('return to editable body','.word-print-preview[open] button[aria-label="关闭"]');
  await c.saveDocument();copyFileSync(file,join(c.savedChecklistSamples,'running-reference.docx'));
  assert.deepEqual(unzipSync(readFileSync(file))[header],unzipSync(seed)[header]);
  for(const step of ['first','second']){
    await c.reopenSavedOffice(name,'.office-page');await inspect(step,'Birch',current);
  }
  assert.equal(new Set(evidence.steps.map(s=>s.id)).size,3);
  copy.check();c.passed('WF-059');
}
