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
import {copyFileSync,mkdirSync,writeFileSync} from 'node:fs';
import {join,dirname} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
import {queryDesktopControls} from './check-xlsx-local-queries-desktop.mjs';

const direct='direct.xlsx',previous='firstsave.xlsx',candidate='renew.xlsx',csv='bxgrp16dir/west.csv';
const sha=data=>createHash('sha256').update(data).digest('hex');
export const queryRebindFixtures=[direct,previous,candidate,csv].map(name=>({name,create(path){
  const dir=process.env[name===csv?'MOKREW_XLSX_QUERY_SAMPLES':'MOKREW_XLSX_REBIND_SAMPLES'];
  assert.ok(dir,'Provide the local-query and rebind External fixtures');
  mkdirSync(dirname(path),{recursive:true});
  copyFileSync(join(dir,name),path);
}}));
const manager='.sheet-source-manager[open]:not(.sheet-connection-properties):not(.sheet-connection-error)';
const prop='.sheet-connection-properties[open]',error='.sheet-connection-error[open]',wizard='.sheet-connection-wizard[open]';
export async function checkQueryRebind(context){
  try{await exercise(context)}
  catch(e){
    await context.shot('rebind-failure').catch(()=>{});
    console.error(await context.evaluate('[...document.querySelectorAll("dialog[open] [role=status]")].map(n=>n.textContent).filter(Boolean)').catch(()=>[]));
    throw e;
  }
}
async function exercise(context){
  const {resize,shot,savedChecklistSamples,openOffice,saveDocument,reopenSavedOffice,pressEnter}=context;
  const {status,bytes,get,wait,gone,frames,tap,click,value,edit,obtain,next,choose,change,grid,btn,input,sel}=queryDesktopControls(context);
  const trace={inputs:Object.fromEntries(queryRebindFixtures.map(({name})=>[name,sha(bytes(name))])),saves:{},screens:[]};
  function archive(){
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'rebind.json'),JSON.stringify(trace,null,2)+'\n');
  }
  async function pic(name){
    await frames();await shot('rebind-'+name);trace.screens.push(name);archive();console.log('rebind',name);
  }
  async function result(){
    for(const [address,expected] of Object.entries({M4:'Key',N4:'Name',O4:'Qty',M5:'A2',N5:'Reef',O5:'0',M6:'A1',N6:'Bay, West',O6:'10'}))
      await value('Readings',address,expected);
  }
  async function enter(name,reopen=false){
    if(reopen)await reopenSavedOffice(name,grid);else await openOffice(name,grid);
    await result();await edit();await obtain('跨工作簿连接(O)…');await wait(manager);
  }
  const openProps=async()=>{await click(manager,'属性(P)…');await wait(prop)};
  const close=async()=>{await click(manager,'关闭');await gone(manager)};
  async function assertProps(imported=false){
    assert.equal(await get(input(prop,'连接名称'),'value'),'west');
    assert.equal(await get(input(prop,'说明'),'value'),'');
    assert.equal(await get(prop+' .connection-file'),'west.csv');
    await wait(btn(prop,'浏览(B)…')+(imported?':disabled':':not(:disabled)'));
    assert.ok(await get(prop,'scrollWidth')<=await get(prop,'clientWidth')+1);
    if(imported)assert.equal(await get(prop+' .connection-source'),'west.csv');
  }
  function checkpoint(name,book){
    const data=bytes(book),zip=unzipSync(data),connections=strFromU8(zip['xl/connections.xml']);
    assert.match(connections,/name="west"[^>]*type="6"/u);
    assert.match(connections,/Microsoft\.Mashup\.OleDb\.1/u);
    assert.doesNotMatch(connections,/renew\.xlsx/u);
    const query=strFromU8(zip['xl/queryTables/queryTable1.xml']);
    const link=/connectionId="(\d+)"/u.exec(query)[1];
    assert.ok(connections.includes('id="'+link+'" name="查询 - west"'));
    trace.saves[name]={book,sha256:sha(data),connections:sha(zip['xl/connections.xml']),query:sha(zip['xl/queryTables/queryTable1.xml'])};
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,name+'.xlsx'),data);
    archive();
  }
  async function resave(book,name){
    const before=await status();
    await tap(grid+' td[data-cell="J3"]');await pressEnter('.worksheet-formula-input','Reopen check');
    await next(before,'edit J3 after reopening');await value('Readings','J3','Reopen check');await result();
    await saveDocument();checkpoint(name,book);await pic(name);
    await reopenSavedOffice(book,grid);await value('Readings','J3','Reopen check');await result();
  }
  await resize(1860,1040);await enter(direct);
  const before=await status();
  await click(manager,'添加(A)…');await choose(csv);await wait(sel(wizard,'编码'));
  await change(sel(wizard,'编码'),'utf-8');
  for(let n=1;n<=3;n++){await click(wizard,'下一步(N)');await wait(wizard+'[data-step="'+n+'"]')}
  await pic('wizard');await click(wizard,'完成(F)');await gone(wizard);await next(before,'add west');
  await wait(btn(manager,'属性(P)…'));await pic('list');await close();
  await saveDocument();checkpoint('firstsave',direct);
  const baseline=await status();
  await obtain('跨工作簿连接(O)…');await openProps();await assertProps();await pic('properties');
  const path=await get(prop+' .connection-source');
  assert.ok(path.endsWith(csv));
  await click(prop,'浏览(B)…');await choose(candidate);await wait(error);
  assert.match(await get(error),/renew\.xlsx/u);
  await pic('failed');await click(error,'确定');await gone(error);await assertProps();
  assert.equal(await get(prop+' .connection-source'),path);
  await pic('return');await click(prop,'确认');await gone(prop);await wait(btn(manager,'属性(P)…'));
  await pic('confirmed');await close();
  const after=await status();
  for(const key of ['id','revision','cursor','dirty'])assert.equal(after[key],baseline[key],key);
  assert.equal(sha(bytes(direct)),trace.saves.firstsave.sha256);
  await result();await pic('unchanged');
  await enter(direct,true);await openProps();await assertProps();await pic('reopened');
  await click(prop,'取消');await gone(prop);await close();await resave(direct,'resaved');
  assert.equal(trace.saves.firstsave.connections,trace.saves.resaved.connections);
  const bytesBefore=bytes(previous);
  await context.toggleMax(false);
  await enter(previous);await openProps();await assertProps(true);await pic('imported');
  await click(prop,'关闭');await gone(prop);await close();await resave(previous,'foreign');
  assert.equal(trace.saves.foreign.connections,sha(unzipSync(bytesBefore)['xl/connections.xml']));
  assert.equal(trace.saves.foreign.query,sha(unzipSync(bytesBefore)['xl/queryTables/queryTable1.xml']));
  for(const name of [csv,candidate])assert.equal(sha(bytes(name)),trace.inputs[name]);
  console.log('Query rebind passed');
}
