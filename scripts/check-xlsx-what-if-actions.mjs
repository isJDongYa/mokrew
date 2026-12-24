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
import {createHash} from 'node:crypto';

export const review='xlsx-04-tables-validation-review.xlsx';
export const plan='what-if-projection.xlsx';
const grid='.worksheet-grid:not([hidden])',ribbon='.document-ribbon:not([hidden]) ';
const cell=ref=>grid+' td[data-cell="'+ref+'"]';
const label=txt=>'[aria-label='+JSON.stringify(txt)+']';
const dialog='.sheet-what-entry[open]';
const button=txt=>dialog+' button'+label(txt);
const input=txt=>dialog+' input'+label(txt);
const item=txt=>'[role^=menuitem]'+label(txt);
const operation=txt=>ribbon+'button'+label(txt);
const hash=data=>createHash('sha256').update(data).digest('hex');

export async function whatIfButton({evaluate,ui,until,mouseClick},name){
  const ready=s=>evaluate('(()=>{const el='+ui(s)+';if(!el)return false;const r=el.getBoundingClientRect();return el.contains(document.elementFromPoint(r.x+r.width/2,r.y+r.height/2))})()');
  const tap=async s=>{await until(()=>ready(s),'reachable '+s);await mouseClick(s)};
  await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const direct=ribbon+'.office-action'+label(name);
  if(await ready(direct))return tap(direct);
  const trigger=ribbon+'.office-group-trigger'+label('模拟分析');
  if(await ready(trigger))await tap(trigger);
  else{await tap(operation('更多功能组'));await tap(item('模拟分析'))}
  await tap('.office-group-popup .office-action'+label(name));
}

export async function checkWhatIfActions({project,ui,evaluate,until,activeDocument,host,openOffice,mouseClick,toggleMax,
    valueOf,resize,shot,gridValue,savedChecklistSamples,mousePoint,call,saveDocument}){
  const bytes=name=>readFileSync(join(project,name));
  const trace={review:hash(bytes(review)),source:hash(bytes(plan)),stages:{}};
  const current=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const get=(s,k)=>evaluate(ui(s)+'?.'+k);
  const visible=s=>evaluate('Boolean('+ui(s)+'?.getClientRects().length)');
  const wait=s=>until(()=>visible(s),'show '+s);
  const gone=s=>until(async()=>!await visible(s),'close '+s);
  const frames=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const tap=async s=>{await wait(s);await frames();await mouseClick(s)};
  const pic=async name=>{await frames();await shot('if-'+name);console.log('what-if '+name)};
  const active=ref=>wait(cell(ref)+'.worksheet-active-cell');
  const choose=async ref=>{await tap(cell(ref));await active(ref);await frames()};
  const value=(ref,n)=>gridValue('Capacity plan',ref,String(n));
  const open=async(file)=>{
    await openOffice(file,grid);
    if(file===plan)await value('D3',62);
    if(!await visible('.worksheet-formula-editing'))await tap('.document-mode'+label('编辑'));
    await tap(ribbon+'[data-office-tab="data"]');await wait(operation('模拟分析'));
  };
  const menu=()=>whatIfButton({evaluate,ui,until,mouseClick},'模拟分析');
  const action=async txt=>{await menu();await tap(item(txt))};
  const seek='单变量求解',table='模拟运算表',solver='规划求解';
  const showSolver=async(ref,name)=>{
    await action(solver);
    const surface='.sheet-solver[role=dialog]';
    const target=surface+' input'+label('目标公式单元格');
    await wait(target);
    assert.equal(await get(target,'value'),ref);
    assert.equal(await get(surface+' input[type=checkbox]','checked'),true);
    await pic(name);await tap(surface+' button'+label('关闭'));await gone(surface);
  };
  const cancel=async()=>{await tap(button('取消'));await gone(dialog)};
  const save=async(name,edited=true)=>{
    if(edited)await saveDocument();
    const data=bytes(plan),state=await current();
    trace.stages[name]={sha256:hash(data),revision:state.revision,cursor:state.cursor};
    if(savedChecklistSamples){
      writeFileSync(join(savedChecklistSamples,name+'.xlsx'),data);
      writeFileSync(join(savedChecklistSamples,'what-if.json'),JSON.stringify(trace,null,2)+'\n');
    }
  };
  await resize(2060,1020);await open(review);await choose('C5');
  const reviewBefore=await current();
  await menu();await wait(item(table));
  assert.equal(await get(item(table),'disabled'),true);assert.equal(await get(operation(table),'disabled'),true);
  await pic('rtmenu');await tap(item(seek));await wait(dialog);
  assert.equal(await get(input('目标单元格'),'value'),'$C$5');await pic('rseek');await cancel();
  await showSolver('$C$5','rsolver');
  await choose('I5');await menu();await wait(item(table));
  assert.equal(await get(item(table),'disabled'),false);assert.equal(await get(operation(table),'disabled'),false);
  await pic('outside');await tap(item(table));await cancel();
  assert.equal((await current()).revision,reviewBefore.revision);
  await toggleMax(false);await open(plan);await choose('D3');
  const before=await current();
  await menu();await wait(item(table));await pic('menu');
  await tap(item(table));await wait(dialog);await pic('tableone');await tap(button('确定'));
  await until(async()=>/可变单元格引用无效/u.test(await get(dialog+' [role=status]','textContent')),'empty input rejected');
  await pic('tableblank');await cancel();await showSolver('$D$3','solver');
  const pick=async(name,ref,want,shotName)=>{
    const target=button('从工作表选择 · '+name);
    await tap(target);await wait(dialog+'.compact');await tap(cell(ref));
    await until(async()=>await get(input(name),'value')===want,'pick '+want);
    await pic(shotName);await tap(target);await gone(dialog+'.compact');
  };
  const solve=async first=>{
    await action(seek);await wait(dialog);
    assert.equal(await get(input('目标单元格'),'value'),'$D$3');
    if(first){await pic('seek');await pick('目标单元格','D3','$D$3','picktarget')}
    await valueOf(input('目标值'),'122');
    if(first)await pick('可变单元格','B3','$B$3','pickinput');
    else{await tap(input('可变单元格'));await tap(cell('B3'))}
    assert.equal(await get(input('可变单元格'),'value'),'$B$3');
    await pic(first?'chosen':'direct');await tap(button('确定'));
    await wait(dialog+' [data-proposed="40"]');
    for(const [ref,n] of Object.entries({B3:40,D3:122,F5:122,H5:122})){
      assert.equal(await get(cell(ref),'dataset.whatPreview'),String(n));
    }
    assert.equal((await current()).revision,before.revision);
    await pic(first?'result':'choice');
  };
  await solve(true);await cancel();await value('B3',20);await value('D3',62);
  await gone(grid+' [data-what-preview]');
  assert.equal((await current()).revision,before.revision);assert.equal((await current()).dirty,false);
  await pic('cancel');await save('cancel',false);
  await solve(false);await tap(button('确定'));await gone(dialog);
  await value('B3',40);await value('D3',122);await value('F5',122);await value('H5',122);
  await pic('accepted');await save('accepted');
  const a=await mousePoint(cell('E5')),b=await mousePoint(cell('F8'));
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...a,button:'left',buttons:1,clickCount:1});
  for(let n=1;n<=5;n++)await call('Input.dispatchMouseEvent',{type:'mouseMoved',
    x:a.x+(b.x-a.x)*n/5,y:a.y+(b.y-a.y)*n/5,button:'left',buttons:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...b,button:'left',clickCount:1});
  await frames();await action(table);await wait(dialog);
  assert.equal(await get(input('模拟表区域'),'value'),'E5:F8');
  await tap(input('输入列变量的引用单元格'));await tap(cell('B3'));await pic('tablepick');
  await tap(button('确定'));await gone(dialog);
  await value('F6',32);await value('F7',62);await value('F8',107);
  await pic('tableout');await save('table');
  assert.equal(trace.stages.cancel.sha256,trace.source);
  assert.equal(trace.stages.accepted.cursor,trace.stages.cancel.cursor+1);
  assert.equal(trace.stages.table.cursor,trace.stages.accepted.cursor+1);
  await toggleMax(false);
}
