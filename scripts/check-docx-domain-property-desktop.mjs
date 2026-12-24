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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync,copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';
import {formValues,pop,splitSubmit} from './check-docx-table-ribbon-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';
import {buttons,tab,q} from './check-docx-table-surface-desktop.mjs';
export const files=['docx-54-inspection-register.docx'];
const digest=b=>createHash('sha256').update(b).digest('hex');
const score='Survey score',instruction='DOCPROPERTY "Survey score" \\# "000"';
export async function domainProperties(c){
  const name=files[0],copy=assertTestCopy(c.project,name),file=join(c.project,name);
  assert.ok(copy.hash.startsWith('d0e7a34e23b6'));
  const seed=open(name,readFileSync(file));
  try{
    assert.equal(seed.apply({kind:'word.insertField',paragraphId:seed.ast().word.blocks[0].id,
      offset:0,instruction,result:'007'}).changed,true);
    writeFileSync(file,seed.serialize());
  }finally{seed.close()}
  const d=localDocxDriver(c);
  const records=[],note=(step,content)=>{records.push({step,...content});d.record('domain-properties',null,{name,hash:copy.hash,records})};
  const snapshot=async()=>{
    const id=await c.activeDocument(),{content}=await c.host.runtime.dispatch('document.preview',{id});
    const props=content.wordPackage.properties.custom.map(({name,valueType,value})=>[name,valueType,value]);
    const field=content.word.fields.find(f=>f.instruction===instruction);
    return {props,binding:field?.documentProperty,value:field?.result};
  };
  const same=(p,q)=>JSON.stringify(p)===JSON.stringify(q);
  const check=async(expected,label)=>c.until(async()=>same(await snapshot(),expected),label);
  const run=async(label,edit,verify)=>{
    const before=await snapshot(),initial=(await d.status()).cursor;
    await edit();await c.until(async()=>(await d.status()).cursor===initial+1,label+' applied once');
    const after=await snapshot();note(label,{before,after});verify(after);
    await d.history('撤销');await check(before,label+' undo');await d.history('重做');await check(after,label+' redo');
    note(label+'-history',{undo:initial,redo:initial+1});
  };
  const cold=async label=>{
    const before=await snapshot();await c.saveDocument();
    const saved=readFileSync(file);copyFileSync(file,join(c.savedChecklistSamples,label+'.docx'));
    await c.reopenSavedOffice(name,'.document-body .office-page');
    await check(before,label+' cold open');assert.equal(copy.check(),digest(saved));
    note(label+'-reopen',{hash:digest(saved),after:await snapshot()});
    if(await c.evaluate('Boolean('+q('button.document-mode[aria-label="编辑"]')+')'))await c.mouseClick('button.document-mode[aria-label="编辑"]');
    await d.observe(tab('reference'));await c.shot(label+'-reopen');
  };
  await c.resize(1640,995);await d.scenario(name);
  const panel='.office-inspection-dialog[open] ';
  const begin=async()=>{
    await c.click('.office-file-menu');await c.hit('custom properties','[role=menuitem][aria-label="自定义属性"]');
    await d.observe(panel+'input[aria-label="属性名称"]');
  };
  const setup=async(label,n,type,input,value)=>{
    await begin();
    await c.valueOf(panel+'input[aria-label="属性名称"]',n);
    await c.valueOf(panel+'select[aria-label="属性类型"]',type);
    await c.valueOf(panel+'input[aria-label="属性值"]',input);await c.shot(label);
    await run(label,()=>c.click(panel+buttons('应用属性')),after=>{
      assert.deepEqual(after.props.at(-1),[n,type,value]);assert.equal(after.value,'007');
    });
  };
  await setup('property-text','Station','lpwstr','009','009');
  await setup('property-time','Gate due','filetime','2026-12-08T20:00:00+08:00','2026-12-08T12:00:00.000Z');
  await setup('property-score',score,'i4','9',9);
  const refresh=async()=>{
    await c.mouseClick(tab('reference'));await clickWordRibbon(c,buttons('更新选定域')+'.office-action:enabled');
    await d.observe(splitSubmit);
    const selected=(await d.word()).fields.find(f=>f.instruction===instruction);
    await formValues(c,{0:selected.id});
    assert.match(await c.evaluate(q(pop+'select')+'.selectedOptions[0].textContent'),/Survey score/);
  };
  await refresh();await run('field-refresh',()=>c.mouseClick(splitSubmit),after=>assert.equal(after.value,'009'));
  await cold('typed');
  await begin();await c.valueOf(panel+'select[aria-label="现有属性"]',score);
  assert.equal(await c.evaluate(q(panel+'input[aria-label="属性值"]')+'.value'),'9');
  await run('removed',()=>c.click(panel+buttons('删除属性')),after=>{
    assert.equal(after.props.length,2);assert.equal(after.value,'009');assert.equal(after.binding.available,false);
  });
  await cold('removed');const state=await d.status();
  await refresh();await c.mouseClick(splitSubmit);await d.observe(pop+'.word-ref-update-error:not([hidden])');
  const message=await c.evaluate(q(pop+'.word-ref-update-error')+'.textContent');
  assert.match(message,/找不到文档属性“Survey score”，已保留原域结果/);
  assert.equal((await snapshot()).value,'009');assert.deepEqual(await d.status(),state);
  note('removed-field',{message,state});await c.shot('property-missing');
  await d.press('Escape','Escape',27);c.passed('WC-114');
}
