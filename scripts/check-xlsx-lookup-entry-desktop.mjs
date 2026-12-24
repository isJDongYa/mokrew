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
import {blank,range,sheet,open,read,sha} from './xlsx-function-roundtrip.mjs';

const file='look.xlsx';
export const lookupEntryFixtures=[{name:file,create:path=>writeFileSync(path,lookupWorkbook())}];
export function lookupWorkbook(){
  const doc=blank(file,{preview:false});
  try{
    doc.apply({kind:'workbook.renameSheet',sheetId:sheet,name:'Cases'});
    doc.apply(range('A8',[['Key','Label'],['K1','One'],['K2','Two'],['K3','Three'],['K4','Four']]));
    doc.apply(range('D8',[['Key','Label'],['K2',null],['K1','Old'],['K4',null],['K9',null]]));
    doc.apply(range('A15',[['Key','Site','Score'],['A','West',10],['A','East',20],['B','East',30],['C','West',40],['D','West',0]]));
    doc.apply(range('E15',[['Key','Site','Score'],['A','East',null],['B','East',99],['X','West',77],['C','East',null],['D','West',null]]));
    doc.apply(range('I15',[['Key','Score'],['Z',null],['Y',null]]));
    doc.apply({kind:'workbook.addSheet',name:'Extra Cases'});
    doc.apply({...range('A1',[['Key','Name'],['K1','Alpha'],['K2','Beta']]),sheet:doc.ast().workbook.sheets[1].id});
    return doc.serialize();
  }finally{doc.close()}
}

export async function checkLookupEntry({activeDocument,host,call,ui,evaluate,until,resize,openOffice,mouseClick,mousePoint,
    valueOf,shot,saveDocument,project,savedChecklistSamples}){
  const grid='.worksheet-grid:not([hidden])',ribbon='.document-ribbon:not([hidden]) ';
  const box='dialog.sheet-lookup[open]:not([data-step="done"])';
  const result='dialog.sheet-lookup[open][data-step="done"]',picker='.sheet-lookup-picker';
  const label=n=>'[aria-label="'+n+'"]',field=n=>box+' '+label(n);
  const cell=ref=>grid+' td[data-cell="'+ref+'"]';
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const get=(s,key='value')=>evaluate(ui(s)+'?.'+key);
  const visible=s=>evaluate('Boolean('+ui(s)+'?.getClientRects().length)');
  const wait=s=>until(()=>visible(s),'show '+s);
  const gone=s=>until(async()=>!await visible(s),'close '+s);
  const frames=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const tap=async s=>{await wait(s);await frames();await mouseClick(s)};
  const pic=async name=>{
    await frames();
    assert.ok(await evaluate('[...document.querySelectorAll("dialog.sheet-lookup[open],.sheet-lookup-picker")].every(d=>d.scrollWidth<=d.clientWidth+1&&!/会员|VIP/.test(d.innerText))'),'dialog width and title '+name);
    await shot('lookup-'+name);
  };
  const record={source:sha(readFileSync(join(project,file))),steps:[],saves:[]};
  const archive=()=>{if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'lookup.json'),JSON.stringify(record,null,2)+'\n')};
  const change=async(title,run,delta=1)=>{
    const before=await status();
    await run();
    const after=await until(async()=>{const state=await status();return state.revision!==before.revision&&state},title);
    assert.equal(after.cursor,before.cursor+delta,title+' is one transaction');
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision==='+JSON.stringify(String(after.revision))),'grid '+title);
    record.steps.push({title,revision:after.revision,cursor:after.cursor});archive();console.log(title);
  };
  const save=async(name,refs,expected)=>{
    await saveDocument();
    const bytes=readFileSync(join(project,file)),doc=open(file,bytes,{preview:false});
    try{
      const actual=refs.split(' ').map(ref=>read(doc,ref).value??null);
      assert.deepEqual(actual,expected,name);
      record.saves.push({name,hash:sha(bytes),refs,actual});
    }finally{doc.close()}
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,name+'.xlsx'),bytes);
    archive();
  };
  const undo=()=>change('撤销',()=>tap('.office-quick-actions button'+label('撤销')+':not(:disabled)'),-1);
  const launch=async()=>{
    await tap(ribbon+'button'+label('查找录入'));
    await wait(field('查找表区域'));
  };
  const close=async()=>{await tap(field('取消'));await gone(box)};
  const pick=async(name,first,last)=>{
    await tap(field('从工作表选择 · '+name));await wait(picker);
    const a=await mousePoint(cell(first)),b=await mousePoint(cell(last));
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...a,button:'left',buttons:1,clickCount:1});
    for(let n=1;n<=5;n++)await call('Input.dispatchMouseEvent',{type:'mouseMoved',
      x:a.x+(b.x-a.x)*n/5,y:a.y+(b.y-a.y)*n/5,button:'left',buttons:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...b,button:'left',clickCount:1});
    const expected='=Cases!$'+first[0]+'$'+first.slice(1)+':$'+last[0]+'$'+last.slice(1);
    await until(async()=>await get(picker+' input')===expected,'drag '+expected);
    await pic('picked-'+first);
    await tap(picker+' button'+label('确定'));await wait(box);
    assert.equal(await get(field(name)),expected);
  };
  const next=async()=>{
    await tap(field('下一步'));await wait(field('开始录入'));await frames();
  };
  const map=async(a,b)=>{
    await launch();
    await valueOf(field('查找表区域'),a);await valueOf(field('录入表区域'),b);
    await next();
  };
  const mappings=()=>evaluate('[...'+ui(box)+'.querySelectorAll(".sheet-lookup-pair select")].map(s=>s.selectedOptions[0].textContent)');
  const expected=['Key(列A)','Key(列E)','Site(列B)','Site(列F)','Score(列C)','Score(列G)'];
  const submit=async(title,count)=>{
    const start=await status();
    const run=async()=>{
      await tap(field('开始录入'));await wait(result);
      assert.ok((await get(result,'textContent')).includes('成功录入'+count+'项数据'));
      await pic(title+'-result');
      await tap(result+' button'+label('确定'));await gone(result);await wait(field('上一步'));
    };
    if(count)await change(title,run);
    else{await run();assert.equal((await status()).revision,start.revision)}
    await close();
  };
  await resize(1728,1000);await openOffice(file,grid);
  if(!await visible('.worksheet-formula-editing'))await tap('.document-mode'+label('编辑'));
  await tap(ribbon+'[data-office-tab="data"]');
  const base=await status();
  await launch();await pic('ranges');
  await tap(field('下一步'));
  await until(async()=>String(await get(box+' .sheet-lookup-status','textContent')).includes('请选择一处数据区域'),'blank ranges');
  await pick('查找表区域','A8','B12');await pick('录入表区域','D8','E12');await pic('both');
  await next();
  assert.deepEqual(await mappings(),['Key(列A)','Key(列D)','Label(列B)','Label(列E)']);
  await pic('mapped');await tap(field('上一步'));await wait(field('下一步'));await next();
  assert.equal((await status()).revision,base.revision);
  await submit('lfirst',3);
  const basic=['Two','One','Four',null];
  await save('lfirst','E9 E10 E11 E12 A8 B10',[...basic,'Key','Two']);
  await map('A15:C20','E15:G20');
  assert.deepEqual(await mappings(),expected);await pic('paired');
  await tap(field('删除 查找字段 2'));
  const summary=box+' .sheet-lookup-summary';
  assert.match(await get(summary,'textContent'),/未匹配 1.*重复键 1/u);
  await tap(summary);
  const choose=field('选择来源行 · 16');
  await wait(choose);assert.equal(await get(choose),'1');
  await valueOf(choose,'2');await frames();
  assert.match(await get(box+' .sheet-lookup-records','textContent'),/G16 ← 20/u);
  await pic('candidate');
  await valueOf(choose,'1');await frames();await submit('lfull',4);
  const refs='G16 G17 G18 G19 G20';
  await save('lfull',refs,[10,30,77,40,0]);await undo();
  await map('A15:C20','E15:G20');
  await tap(field('仅填空白单元格'));await pic('blanks');await submit('lblank',2);
  await save('lblank',refs,[20,99,77,null,0]);await undo();
  await map('A15:C20','E15:G20');
  await tap(field('向左插入新增列'));await pic('insert');await submit('ladd',3);
  await save('ladd',refs+' G15 H15 H17 H18 J15 K15',[20,30,null,null,0,null,'Score',99,77,'Key','Score']);await undo();
  await map('A15:C20','I15:J17');
  assert.match(await get(box+' .sheet-lookup-status','textContent'),/没有匹配记录/u);
  await pic('none');await submit('lzero',0);
  const prior=await status();
  await map('A15:C20','E15:G20');
  await tap(field('删除 查找字段 2'));await tap(summary);await wait(choose);
  await valueOf(choose,'2');await close();
  assert.equal((await status()).revision,prior.revision);
  await map('A15:C20','E15:G20');await tap(field('删除 查找字段 2'));await tap(summary);
  await valueOf(choose,'2');await submit('lsecond',4);
  await save('lsecond',refs,[20,30,77,40,0]);await undo();
  await map("='Extra Cases'!$A$1:$B$3",'D8:E12');await submit('lextra',2);
  await save('lextra','E9 E10 E11 E12',['Beta','Alpha','Four',null]);await undo();
  archive();console.log('Lookup entry passed');
}
