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
import {join} from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';
import {owner,tool} from './check-pdf-core-metrics-desktop.mjs';

const mixed='pdf-ui-mixed-native-ocr-line-20261211.pdf';
export const pdfOcrDropFixtures=[mixed];

export async function checkPdfOcrDropDesktop(ctx) {
  const {openOffice,resize,ui,evaluate,until,hit,valueOf,shot,project,host,activeDocument,savedChecklistSamples}=ctx;
  const file=join(project,mixed),initial=readFileSync(file);
  await resize(1510,980);
  await owner(ctx);
  await openOffice(mixed,'.pdf-stage[data-page="1"] canvas.pdf-page');
  await hit('edit a working copy of a mixed scan','button.document-mode[aria-label="编辑"]');
  const id=await activeDocument();
  const status=()=>host.runtime.dispatch('document.status',{id});
  const query=async(scope,extra={})=>(await tool(ctx,'document_read',{id,pdf:{page:1,scope,...extra}})).content;
  const before=await status(),body=await query('text');
  const panel='.pdf-ocr-panel ';
  const button=name=>panel+'button[aria-label='+JSON.stringify(name)+']:enabled';
  await hit('open local recognition tools','[role=tab][aria-label="工具"]');
  await hit('inspect the current scan','button[aria-label="扫描识别"]');
  const lang=panel+'select[aria-label="识别语言"]';
  await until(()=>evaluate('!!'+ui(lang+' option[value="en-US"]')),'local recognition languages');
  await valueOf(lang,'en-US');
  await hit('recognize both scanned parts',button('识别当前页'));
  const lines=panel+'[data-ocr-page="1"] textarea';
  const values=()=>evaluate('Array.from(document.querySelectorAll('+JSON.stringify(lines)+'),e=>e.value)');
  await until(async()=> (await values()).length===2,'two recognized lines',30000);
  const prior=await query('ocr-candidates');
  assert.deepEqual(await values(),prior.items.map(row=>row.text));
  assert.equal(prior.total,2);
  const control=ui(button('移除第 1 条识别候选'));
  const dimensions=await evaluate('(()=>{const b='+control+';b.scrollIntoView({block:"center"});return [b.clientWidth,b.scrollWidth,b.clientHeight,b.scrollHeight]})()');
  assert.ok(dimensions[0]>=dimensions[1] && dimensions[2]>=dimensions[3] && dimensions[0]>60,JSON.stringify(dimensions));
  await shot('pdf-ocr-drop-before');
  await hit('discard only the first suggestion',button('移除第 1 条识别候选'));
  await until(async()=> (await values()).length===1,'remove the selected line');
  const after=await query('ocr-candidates');
  assert.notEqual(after.candidateId,prior.candidateId);
  assert.deepEqual(after.items,prior.items.slice(1));
  assert.deepEqual(await values(),['NATIVE ALPHA']);
  assert.deepEqual((await query('text')).items,body.items);
  assert.deepEqual(await status(),before);
  await shot('pdf-ocr-drop-survivor');
  await hit('discard the remaining candidate',button('移除第 1 条识别候选'));
  await until(async()=> (await values()).length===0,'no candidate left');
  const empty=await query('ocr-candidates');
  assert.equal(empty.stage,'none');
  assert.equal(empty.total,0);
  assert.ok(!await evaluate('!!'+ui(button('写入可搜索文字层'))));
  await shot('pdf-ocr-drop-empty');
  await hit('recognize the page explicitly after clearing',button('识别当前页'));
  await until(async()=> (await values()).length===2,'fresh candidate branch',30000);
  const rerun=await query('ocr-candidates');
  assert.notEqual(rerun.candidateId,after.candidateId);
  assert.notEqual(rerun.candidateId,prior.candidateId);
  assert.deepEqual((await query('text')).items,body.items);
  assert.deepEqual(await status(),before);
  assert.deepEqual(readFileSync(file),initial);
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'ocr-drop.json'),JSON.stringify({
    mixed,revision:before.revision,prior:prior.candidateId,after:after.candidateId,empty:empty.stage,
    rerun:rerun.candidateId,kept:after.items.map(row=>[row.lineId,row.text])
  },null,2));
  console.log('Removed OCR candidates 2 → 1 → 0 and explicitly rescanned. Session, text and original bytes remained unchanged.');
}
