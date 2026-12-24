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
import {copyFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import {session} from './check-docx-shape-drawing-desktop.mjs';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {fieldProfileFixtures,profileFields,fieldProfile} from './docx-field-profile-cases.mjs';
import {fieldContextFixtures} from './docx-field-context-cases.mjs';
import {fieldsFixtures} from './docx-field-cases.mjs';

export const samples=[fieldProfileFixtures[0],fieldContextFixtures[0],fieldsFixtures[0]];
const form='.form-popover form ';
const control=label=>form+'[aria-label="'+label+'"]';
const apply=form+'button[type=submit]';

async function fieldSession(c,key,name){
  const {t,d,note,wait,history}=await session(c,key,name);
  const read=async()=>(await t.read({scope:'fields',limit:100})).items;
  let state=await read(),depth=(await d.status()).cursor;
  note('original',{fields:state});
  const step=async(label,run)=>{
    const prev=state;
    await run();await wait(depth+1);await d.idle();
    state=await read();note(label,{fields:state});await c.shot(label);
    await history('撤销',depth);assert.deepEqual(await read(),prev);
    await history('重做',++depth);assert.deepEqual(await read(),state);
    return state;
  };
  const find=instruction=>{
    const f=state.find(x=>x.instruction===instruction);
    assert.ok(f,'missing '+instruction);return f;
  };
  const select=async(label,id,pairs=[])=>{
    await d.command(label);await d.change(control('域'),id);
    assert.equal(await d.node(control('域'),'n.value'),id);
    for(const [key,value] of pairs)await d.change(control(key),value);
    await d.click(apply);
  };
  const lock=(id,locked)=>select('锁定或解锁域',id,[['状态',locked?'lock':'unlock']]);
  const refresh=()=>d.command('更新所有正文域');
  const reopen=async(label='reopened')=>{
    await t.pages(label+'-live');await t.reopen();await t.pages(label);
    const fields=await read();note(label,{fields});assert.deepEqual(fields,state);
    await c.shot(label);
  };
  return {d,t,note,read,step,find,lock,select,refresh,reopen};
}

export async function profileAndScope(c){
  const key=process.env.MOKREW_DOCX_SCENARIO;
  const [name,other]=samples;
  const {d,step,lock,find,refresh,reopen,select,note}=await fieldSession(c,key,name);
  const id=find('USERNAME').id,previous=find('USERNAME').result;
  const labels=['姓名','姓名缩写','通信地址'];
  await step('locked',()=>lock(id,true));
  assert.equal(find('USERNAME').locked,true);
  const depth=(await d.status()).cursor;
  await d.command('字段用户信息');
  for(const [i,value] of Object.values(fieldProfile).entries())await d.change(control(labels[i]),value);
  await d.click(apply);
  assert.equal((await d.status()).cursor,depth);
  const all=await step('first-refresh',refresh);
  assert.equal(find('USERNAME').result,previous);
  assert.equal(find('USERINITIALS').result,profileFields.USERINITIALS);
  assert.equal(find('USERADDRESS').result,profileFields.USERADDRESS);
  await step('unlocked',()=>lock(id,false));
  assert.equal(find('USERNAME').result,previous);
  const next=await step('only-name',()=>select('更新选定域',id));
  assert.equal(find('USERNAME').result,profileFields.USERNAME);
  assert.deepEqual(next.slice(1),all.slice(1));
  await reopen();
  await d.click('button.document-mode[aria-label="编辑"]');await d.idle();
  const readProfile=async()=>{
    await d.command('字段用户信息');await d.observe(control('姓名'));
    const values=[];
    for(const label of labels)values.push(await d.node(control(label),'n.value'));
    await d.press('Escape','Escape',27);await d.idle();return values;
  };
  const same=await readProfile();note('current',{same});assert.deepEqual(same,Object.values(fieldProfile));
  const extra='<w:p><w:r><w:t>Dispatch: </w:t></w:r>'+
    ['USERNAME','USERINITIALS','USERADDRESS'].map(name=>'<w:fldSimple w:instr="'+name+'"><w:r><w:t>Other draft</w:t></w:r></w:fldSimple>').join('')+'</w:p>';
  probe(c,other).prepare(xml=>xml.replace('<w:body>','<w:body>'+extra));
  for(const report of ['placements','original']){
    const f=join(c.savedChecklistSamples,report+'.json');
    copyFileSync(f,join(c.savedChecklistSamples,'first-'+report+'.json'));
  }
  await c.toggleMax(false);
  const second=await fieldSession(c,key+'-other',other);
  const blank=await readProfile();second.note('other',{blank});assert.deepEqual(blank,['','','']);
  const fields=await second.step('other-refresh',second.refresh);
  const user=fields.filter(f=>f.instruction.startsWith('USER'));
  assert.deepEqual(user.map(f=>f.result),['Other draft','Other draft','Other draft']);
  await second.reopen('other-reopened');
  c.passed('UI-T233-profile');
}

export async function selectionTargets(c){
  const key=process.env.MOKREW_DOCX_SCENARIO,name=samples[1];
  const domain='d20-field.invalid';
  const withFields='<w:p><w:bookmarkStart w:name="LocalStep" w:id="6"/><w:r><w:t>Reference target</w:t></w:r><w:bookmarkEnd w:id="6"/></w:p>'+
    '<w:p><w:fldSimple w:instr="HYPERLINK &quot;https://'+domain+'/external&quot;"><w:r><w:t>Walk to entry</w:t></w:r></w:fldSimple></w:p>'+
    '<w:p><w:fldSimple w:instr="REF MissingPermit"><w:r><w:t>Earlier result</w:t></w:r></w:fldSimple></w:p>';
  probe(c,name).prepare(xml=>xml.replace('<w:body>','<w:body>'+withFields));
  const size=readFileSync(join(c.project,name)).length;
  await c.call('Network.enable');await c.call('Network.setBlockedURLs',{urls:['*'+domain+'*']});
  const {d,step,lock,find,refresh,reopen,select,note,read}=await fieldSession(c,key,name);
  const single=find('FILESIZE'),later=find('FILESIZE \\k'),original=await read();
  await step('size',()=>select('更新选定域',single.id));
  assert.equal(find('FILESIZE').result,String(size));
  assert.deepEqual((await read()).filter(x=>x.id!==single.id),original.filter(x=>x.id!==single.id));
  await step('hold',()=>lock(later.id,true));
  const missing=find('REF MissingPermit'),before=(await d.status()).cursor;
  await select('更新选定域',missing.id);
  const warn=form+'.word-ref-update-error:not([hidden])';
  await d.observe(warn);const message=await d.node(warn,'n.innerText');
  assert.match(message,/未更新.*MissingPermit/u);note('notice',{message});await c.shot('missing');
  await d.press('Escape','Escape',27);await d.idle();assert.equal((await d.status()).cursor,before);
  await step('all-fields',refresh);
  assert.equal(find(later.instruction).result,later.result);
  assert.equal(find('FILESIZE \\m').result,String(Math.round(size/1048576)));
  assert.equal(find(missing.instruction).result,missing.result);
  const link=(await read()).find(f=>f.instruction.startsWith('HYPERLINK'));
  await step('target',()=>select('修改超链接域目标',link.id,[['目标地址或书签','#LocalStep']]));
  assert.equal(find('HYPERLINK \\l "LocalStep"').result,link.result);
  await step('release',()=>lock(later.id,false));
  const held=await read();assert.equal(find(later.instruction).result,later.result);
  await step('kbytes',()=>select('更新选定域',later.id));
  assert.equal(find(later.instruction).result,String(Math.round(size/1024)));
  assert.deepEqual((await read()).filter(f=>f.id!==later.id),held.filter(f=>f.id!==later.id));
  await reopen();
  const attempts=await c.evaluate('performance.getEntriesByType("resource").filter(e=>e.name.includes("'+domain+'")).map(e=>e.name)');
  note('requests',{attempts});assert.deepEqual(attempts,[]);
  c.passed('UI-T232-single-all','UI-T233-local');
}

export async function nestedRefresh(c){
  const key=process.env.MOKREW_DOCX_SCENARIO;
  const {d,t,step,select,note,reopen,read}=await fieldSession(c,key,samples[2]);
  const prior=await read(),outer=prior.find(f=>f.instruction.startsWith('IF '));
  const inner=prior.find(f=>f.instruction==='DOCVARIABLE PressureStage');
  const inputs=(await t.read({scope:'fields',id:outer.id})).dependencies.inputs;
  assert.deepEqual(inputs.items,[inner.id]);
  const cursor=(await d.status()).cursor;
  const after=await step('nested',()=>select('更新选定域',outer.id));
  const changes=after.filter((f,i)=>JSON.stringify(f)!==JSON.stringify(prior[i]));
  note('nested-dependencies',{changes,inputs});
  assert.deepEqual(changes.map(f=>f.id),[outer.id]);
  assert.equal(after.find(f=>f.id===outer.id).result,'Ready');
  assert.equal(after.find(f=>f.id===inner.id).result,'3');
  assert.equal((await d.status()).cursor,cursor+1);
  const evaluated=await step('explicit-input',()=>select('更新选定域',inner.id));
  assert.equal(evaluated.find(f=>f.id===inner.id).result,'7');
  assert.equal(evaluated.find(f=>f.id===outer.id).result,'Ready');
  assert.equal((await d.status()).cursor,cursor+2);
  await reopen();c.passed('UI-T232-nested');
}

export async function showAndPrint(c){
  const key=process.env.MOKREW_DOCX_SCENARIO,name=samples[2];
  const {runNativeMenu}=await import('./check-docx-menu-pages-desktop.mjs');
  const {d,note,find,step,reopen,select,read}=await fieldSession(c,key,name);
  const paper='.document-body .office-page ';
  const author=find('AUTHOR');
  await step('author',()=>select('更新选定域',author.id));
  const data=await read(),state=await d.status(),disk=readFileSync(join(c.project,name));
  const field=paper+'[data-word-field-id="'+author.id+'"]';
  const outside=paper+'p[data-word-paper-text]:not(:has([data-word-field-id]))';
  const marker=paper+'[data-word-field-id="'+find('SET GateState "Inspection clear"').id+'"]';
  const shading=()=>d.node(field,'getComputedStyle(n).backgroundImage');
  const toggle=async visible=>{
    await d.command('显示域代码');
    await c.until(()=>d.node(field,'n.hasAttribute("data-word-field-code")==='+visible),'code mode '+visible);
    const value=await d.node(field,'n.textContent');
    assert.equal(value,visible?'{ AUTHOR }':'Rina Patel');
    if(visible)assert.match(await d.node(marker,'n.textContent'),/SET GateState/u);
    else assert.equal(await d.node(marker,'n.textContent'),'');
  };
  await d.click(field);await d.observe(field+'[data-word-field-focused]');
  assert.match(await shading(),/^linear-gradient/u);
  await toggle(true);await c.shot('inside');await toggle(false);
  await d.clickGlyph(outside,1);await d.idle();
  assert.equal(await shading(),'none');
  await d.command('显示域底纹');assert.match(await shading(),/^linear-gradient/u);
  await d.command('显示格式标记');await d.observe('.word-format-mark');
  await toggle(true);await c.shot('outside');
  await runNativeMenu(c,key,async(_press,_rows,send)=>{
    await send('文件/打印预览');
    const sheets='dialog.word-print-preview[open] .word-print-sheets';
    await d.observe(sheets+' .word-print-paper');
    const text=await d.node(sheets,'n.textContent');
    assert.ok(text.includes('Rina Patel')&&!text.includes('{ AUTHOR }')&&!text.includes('SET GateState'));
    assert.equal(await d.node(sheets,'n.querySelectorAll("[data-word-field-code],.word-format-mark").length'),0);
    const background=await d.node(sheets+' [data-word-field-id="'+author.id+'"]','n && getComputedStyle(n).backgroundImage');
    assert.equal(background,'none');note('print',{text,background});
    await c.shot('print');await d.press('Escape','Escape',27);await d.idle();
  });
  await toggle(false);
  await d.command('显示格式标记');await d.command('显示域底纹');
  assert.deepEqual(await read(),data);
  const after=await d.status();assert.equal(after.revision,state.revision);assert.equal(after.cursor,state.cursor);
  assert.deepEqual(readFileSync(join(c.project,name)),disk);
  note('view-only',{from:state.revision,to:after.revision});await reopen();c.passed('UI-T231');
}
