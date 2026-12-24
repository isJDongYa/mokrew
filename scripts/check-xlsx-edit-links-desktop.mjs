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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
import {blank,open,read,sheet,sha,set} from './xlsx-function-roundtrip.mjs';

const plain='xlsx-04-tables-validation-review.xlsx',linked='xlsx-10-formula-auditing.xlsx',source='remote-readings.xlsx';
export const editLinksFixtures=[plain,linked,{name:source,create:path=>{
  const doc=blank(source,{preview:false});
  try{
    doc.apply({kind:'workbook.renameSheet',sheetId:sheet,name:'Remote'});
    doc.apply(set('B4',73));writeFileSync(path,doc.serialize());
  }finally{doc.close()}
}}];

export async function checkEditLinks({project,host,ui,evaluate,until,activeDocument,resize,openOffice,mouseClick,hit,toggleMax,
    shot,saveDocument,savedChecklistSamples}){
  const grid='.worksheet-grid:not([hidden])',ribbon='.document-ribbon:not([hidden]) ';
  const panel='.sheet-edit-links[open]',warning='.sheet-link-warning[open]',picker='.path-picker[open]';
  const label=s=>'[aria-label='+JSON.stringify(s)+']';
  const command=ribbon+'button'+label('编辑链接');
  const button=txt=>panel+' button'+label(txt);
  const entry=panel+' [role=option]';
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const visible=s=>evaluate('Boolean('+ui(s)+'?.getClientRects().length)');
  const wait=s=>until(()=>visible(s),'show '+s);
  const gone=s=>until(async()=>!await visible(s),'close '+s);
  const get=(s,k='textContent')=>evaluate(ui(s)+'?.'+k);
  const frames=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const tap=async s=>{await wait(s);await frames();await mouseClick(s)};
  const close=async()=>{await tap(button('关闭'));await gone(panel)};
  const reachable=s=>evaluate('(()=>{const el='+ui(s)+';if(!el)return false;const r=el.getBoundingClientRect();return el.contains(document.elementFromPoint(r.x+r.width/2,r.y+r.height/2))})()');
  const show=async()=>{
    await wait(command+':not(:disabled)');await frames();
    let target=command;
    if(!await reachable(target)){
      const group=ribbon+'.office-group-trigger'+label('链接');
      if(await reachable(group))await tap(group);
      else{await tap(ribbon+'button'+label('更多功能组'));await tap('[role=menuitem]'+label('链接'))}
      target='.office-group-popup button'+label('编辑链接');
    }
    await until(()=>reachable(target),'link action reachable');await tap(target);await wait(entry);
  };
  const edit=async file=>{
    await openOffice(file,grid);
    if(!await visible('.worksheet-formula-editing'))await tap('.document-mode'+label('编辑'));
    await tap(ribbon+'[data-office-tab="data"]');await wait(command);
  };
  const filename=join(project,linked);
  const record={source:sha(readFileSync(filename)),upstream:sha(readFileSync(join(project,source))),steps:[]};
  const archive=()=>{if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'edit-links.json'),JSON.stringify(record,null,2)+'\n')};
  const step=async(title,fn,delta=1)=>{
    const before=await status();await fn();
    const after=await until(async()=>{const state=await status();return state.revision!==before.revision&&state},title);
    assert.equal(after.cursor,before.cursor+delta);
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision==='+JSON.stringify(String(after.revision))),'grid '+title);
    await frames();
    record.steps.push({title,cursor:after.cursor,revision:after.revision});archive();console.log(title);
  };
  const choose=async title=>{
    await tap(button(title));
    const address=picker+' .path-picker-toolbar input';await wait(address);
    await evaluate('(()=>{const box='+ui(address)+';box.value='+JSON.stringify(project)+';box.form.requestSubmit()})()');
    const item=picker+' .path-picker-list[aria-busy="false"] .path-picker-row[data-path='+JSON.stringify(join(project,source))+']';
    await wait(item);await hit('authorize local data source',item);
    await tap(picker+' .path-picker-accept:not(:disabled)');await gone(picker);
  };
  const ready=async()=>{await until(async()=>!await get(panel,'inert'),'link action finished')};
  await resize(1728,1000);await edit(plain);
  assert.equal(await get(command,'disabled'),true);await shot('links-disabled');await toggleMax(false);
  await edit(linked);
  const base=await status();await show();
  assert.ok((await get(entry)).includes(source));assert.match(await get(panel),/已保存缓存/u);
  assert.equal(await get(panel+' .sheet-link-location','title'),'/fixture/remote-readings.xlsx');
  assert.ok(await evaluate(ui(panel)+'.scrollWidth<='+ui(panel)+'.clientWidth+1'));
  assert.deepEqual(await evaluate('[...'+ui(panel)+'.querySelectorAll(".sheet-link-actions button")].map(b=>b.ariaLabel)'),
    ['更新值(U)','更改源(N)…','打开源文件(O)','断开链接(B)','检查状态(C)']);
  await shot('links-dialog');
  await tap(button('启动提示(S)…'));await wait(panel+' .sheet-link-prompts');
  assert.equal(await evaluate(ui(panel)+'.querySelectorAll("input[type=radio]").length'),3);
  await shot('links-prompts');
  const mode=name=>panel+' input[type=radio][value='+name+']';
  await tap(mode('remind'));await close();await show();
  assert.match(await get(panel+' .sheet-link-message'),/请选择本地源文件/u);
  await tap(button('启动提示(S)…'));assert.equal(await get(mode('remind'),'checked'),true);
  await tap(mode('ask'));await tap(button('启动提示(S)…'));
  await tap(button('检查状态(C)'));await ready();
  assert.match(await get(panel+' .sheet-link-message'),/未选择本地源/u);
  for(const title of ['更新值(U)','更改源(N)…','打开源文件(O)','选择刷新文件']){
    await tap(button(title));await wait(picker);
    await tap(picker+' button'+label('取消'));await gone(picker);
    await wait(entry);assert.equal((await status()).revision,base.revision);
  }
  await choose('更新值(U)');await ready();
  assert.match(await get(panel+' .sheet-link-message'),/请.*当前链接/u);
  assert.equal((await status()).revision,base.revision);await shot('links-mismatch');
  const detach=()=>tap(button('断开链接(B)'));
  await detach();await wait(warning);await shot('links-confirm');
  await tap(warning+' button'+label('取消'));await gone(warning);await wait(entry);
  assert.equal((await status()).revision,base.revision);
  await close();await show();await tap(button('定位引用'));await gone(panel);
  await wait(grid+' td.worksheet-active-cell[data-cell="B14"]');await shot('links-reference');
  await show();await detach();
  await step('断开链接并保留值',()=>tap(warning+' button'+label('断开链接(B)')));
  await gone(warning);await ready();await gone(entry);
  assert.equal(await evaluate(ui(panel)+'.querySelectorAll(".sheet-link-actions button:disabled").length'),5);
  await shot('links-empty');await close();
  await wait(command+':disabled');await shot('links-detached');await saveDocument();
  const bytes=readFileSync(filename),parts=unzipSync(bytes),doc=open(linked,bytes,{preview:false});
  try{
    const value=read(doc,'B14');
    assert.equal(value.value,52);assert.ok(!value.formula);
    assert.equal(doc.ast().workbook.externalReferences.length,0);
    assert.ok(!Object.keys(parts).some(name=>name.startsWith('xl/externalLinks/')));
    record.detached={hash:sha(bytes),cell:'B14',value:value.value};
  }finally{doc.close()}
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'lkdone.xlsx'),bytes);
  await step('撤销断开',()=>tap('.office-quick-actions button'+label('撤销')+':not(:disabled)'),-1);
  await show();await step('更改源',()=>choose('更改源(N)…'));await ready();
  await tap(button('检查状态(C)'));await ready();
  assert.match(await get(entry),/正常/u);
  await step('更新值',()=>tap(button('更新值(U)')));await ready();await close();
  assert.equal((await get(grid+' td[data-cell="B14"]')).trim(),'73');
  await shot('links-refreshed');
  await saveDocument();
  const updated=readFileSync(filename),refreshed=unzipSync(updated);
  assert.match(strFromU8(refreshed['xl/externalLinks/externalLink1.xml']),/<(?:\w+:)?v>73<\/(?:\w+:)?v>/u);
  const reopened=open(linked,updated,{preview:false});
  try{
    const result=read(reopened,'B14');
    assert.equal(result.value,73);assert.equal(result.formula?.text,'[1]Remote!$B$4');
    record.refreshed={hash:sha(updated),cell:'B14',cache:73,value:result.value,formula:result.formula.text};
  }finally{reopened.close()}
  if(savedChecklistSamples){
    writeFileSync(join(savedChecklistSamples,'lkrefresh.xlsx'),updated);
    writeFileSync(join(savedChecklistSamples,source),readFileSync(join(project,source)));
  }
  await show();await tap(button('打开源文件(O)'));await gone(panel);
  await wait('.tab[data-active=true] button'+label(source));
  record.opened=source;archive();
  console.log('Edit links passed');
}
