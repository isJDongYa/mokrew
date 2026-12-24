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
import {copyFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {queryDesktopControls} from './check-xlsx-local-queries-desktop.mjs';

const book='pivot-filter.xlsx',sheet='Station values (2)';
const sha=data=>createHash('sha256').update(data).digest('hex');
export const queryFilterFixtures=[{name:book,create(path){
  const sample=process.env.MOKREW_XLSX_QUERY_PIVOT_SAMPLE;
  assert.ok(sample,'MOKREW_XLSX_QUERY_PIVOT_SAMPLE must point to the saved pivot fixture');
  copyFileSync(sample,path);
}}];

export async function checkQueryFilter(context){
  const {openOffice,saveDocument,reopenSavedOffice,ui,until,evaluate,valueOf,shot,savedChecklistSamples,resize}=context;
  const {status,bytes,get,wait,gone,frames,tap,click,value,edit,next,grid,input,sel,btn}=queryDesktopControls(context);
  const dock='.sheet-query-fields.sheet-pivot-dock',panel='.sheet-query-filter';
  const page=sel(dock,'筛选器字段'),pick=btn(grid+' td[data-cell="B1"]','报表筛选');
  const state=async()=>{
    const {cursor,revision,dirty}=await status();
    return {cursor,revision,dirty,sha256:sha(bytes(book))};
  };
  const trace={input:sha(bytes(book)),states:{},screens:[]};
  const pic=async name=>{
    await frames();await shot('qf-'+name);
    trace.states[name]=await state();trace.screens.push(name);
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'filter.json'),JSON.stringify(trace,null,2)+'\n');
    console.log('query filter '+name);
  };
  const point=async cell=>{
    await context.pressEnter('.worksheet-formula-editing > input:first-child',cell);
    await wait(grid+' td[data-cell="'+cell+'"].worksheet-active-cell');
    await wait(page);
  };
  const save=async name=>{
    await saveDocument();assert.equal((await status()).dirty,false);
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,name+'.xlsx'),bytes(book));
    await pic(name);
  };
  const apply=async reason=>{
    const before=await status();await click(panel,'确定');await gone(panel);await next(before,reason);
  };
  const set=async val=>{
    const before=await status();
    await valueOf(page,val);await next(before,'assign report filter '+val);await wait(page);
    assert.equal(await get(page,'value'),val);
  };
  const history=async(undo,name)=>{
    const before=await status();await click('.office-quick-actions',undo?'撤销':'重做');
    const after=await until(async()=>{const s=await status();return s.revision!==before.revision&&s},name);
    assert.equal(after.cursor,before.cursor+(undo?-1:1));
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision==='+JSON.stringify(String(after.revision))),'paint '+name);
    await pic(name);
  };
  const values=async cells=>{for(const [key,v] of Object.entries(cells))await value(sheet,key,v)};
  const original={A1:'Stage',B1:'求和项:Flow',A2:'Afternoon',B2:385,B3:40,B4:40,A5:'总计',B5:465};
  const full={A1:'Valve',B1:'(全部)',A3:'Stage',B3:'求和项:Flow',B4:385,B5:40,B6:40,B7:465};
  const one={A1:'Valve',B1:'Cedar',A4:'Afternoon',B4:330,B5:330,B6:'',B7:''};
  const two={A1:'Valve',B1:'(多项)',B4:330,A5:'Morning',B5:30,B6:360,B7:''};
  const removed={...full,A1:'',B1:''};
  const toggle=name=>tap(input(panel,name));
  try{
    await resize(1920,1050);await openOffice(book,grid);await edit();await point('A1');await values(original);
    await pic('before');await set('0');await wait(pick);await values(full);await save('all');
    const before=await state();await tap(pick);await wait(input(panel,'Cedar'));await pic('pick');
    await toggle('(全部)');assert.equal(await get(btn(panel,'确定'),'disabled'),true);
    await evaluate('(()=>{const el='+ui(input(panel,'搜索筛选项'))+';el.value="Ced";el.dispatchEvent(new Event("input",{bubbles:true}))})()');
    await gone(input(panel,'Pine'));await toggle('Cedar');
    await pic('selecting');await click(panel,'取消');await gone(panel);await values(full);
    assert.deepEqual(await state(),before);await pic('cancel');
    await tap(pick);await toggle('(全部)');await toggle('Cedar');await apply('one');
    await values(one);await save('one');await tap(pick);
    await wait(input(panel,'Pine'));assert.equal(await get(input(panel,'Cedar'),'checked'),true);
    assert.equal(await get(input(panel,'Pine'),'checked'),false);
    await toggle('Pine');await apply('two');await values(two);await save('two');
    await point('A3');await set('');await gone(pick);await values(removed);await pic('remove-filter');
    for(const [i,expected] of [two,one,full,original].entries()){
      await history(true,'undo'+(i+1));await values(expected);
    }
    for(const [i,expected] of [full,one,two].entries()){
      await history(false,'redo'+(i+1));await values(expected);
    }
    assert.equal((await state()).dirty,false);
    await reopenSavedOffice(book,grid);await edit();await point('B1');await wait(pick);await values(two);
    await click(dock,'报表筛选项');await wait(input(panel,'Pine'));
    for(const name of ['Cedar','Maple','Oak','Pine','Spare'])
      assert.equal(await get(input(panel,name),'checked'),['Cedar','Pine'].includes(name));
    await pic('reopen');await click(panel,'取消');await gone(panel);
    await point('A3');await set('');await gone(pick);
    await values(removed);await save('removed');
    await reopenSavedOffice(book,grid);await values(removed);await pic('final');
    console.log('Query filter passed');
  }catch(e){
    await shot('qf-failure').catch(()=>{});
    console.log('Filter warnings',await evaluate('[...document.querySelectorAll(".sheet-query-filter [role=status],.sheet-query-warning")].map(e=>e.textContent)'));
    throw e;
  }
}
