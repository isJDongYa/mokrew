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
import {mkdirSync,copyFileSync,readFileSync,renameSync,writeFileSync} from 'node:fs';
import {join,dirname,basename} from 'node:path';
import {createHash} from 'node:crypto';
import {strFromU8,unzipSync} from 'fflate';

const workbook='frdel.xlsx',source='bxgrp16out.xlsx',folder='bxgrp16dir';
const sheet='Station values',same='Station_values',combined='合并结果-'+folder;
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const fixtures=[[workbook,workbook],['grdel.xlsx',source],['refresh215.xlsx','v2/'+source],
  ['refresh330.xlsx','v3/'+source],[folder+'/east.csv',folder+'/east.csv'],[folder+'/west.csv',folder+'/west.csv']];
export const localQueryFixtures=fixtures.map(([sample,name])=>({name,create(path){
  const dir=process.env.MOKREW_XLSX_QUERY_SAMPLES;
  assert.ok(dir,'MOKREW_XLSX_QUERY_SAMPLES must point to local-queries-20261216/external');
  mkdirSync(dirname(path),{recursive:true});
  copyFileSync(join(dir,sample),path);
}}));

const grid='.worksheet-grid:not([hidden])';
const ribbon='.document-ribbon:not([hidden]) ';
const manager='.sheet-source-manager[open]',picker='.path-picker[open]',report='.sheet-refresh-report[open]';
const importer='.sheet-query-import[open]',editor='.sheet-query-editor[open]',options='.sheet-query-output[open]';
const label=name=>'[aria-label='+JSON.stringify(name)+']';
const btn=(root,name)=>root+' button'+label(name);
const menu=name=>'[role^=menuitem]'+label(name);
const sel=(root,name)=>root+' select'+label(name);
const input=(root,name)=>root+' input'+label(name);
const command=name=>ribbon+'.office-action'+label(name);

export async function checkLocalQueries(context){
  try{await exercise(context)}
  catch(e){
    await context.shot('q-failure').catch(()=>{});
    const reason=await context.evaluate('[...document.querySelectorAll("dialog[open] [role=status]")].map(el=>el.textContent).filter(Boolean)').catch(()=>[]);
    if(reason.length)console.log('Query dialog',reason);
    throw e;
  }
}

export function queryDesktopControls({project,activeDocument,host,ui,until,evaluate,gridValue,mouseClick,hit,valueOf}){
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const bytes=name=>readFileSync(join(project,name));
  const get=(selector,p='textContent')=>evaluate(ui(selector)+'?.'+p);
  const present=selector=>evaluate('!!'+ui(selector)+'?.getClientRects().length');
  const wait=selector=>until(()=>present(selector),'visible '+selector);
  const gone=selector=>until(async()=>!await present(selector),'closed '+selector);
  const frames=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const reachable=s=>evaluate('(()=>{const el='+ui(s)+';if(!el)return false;const b=el.getBoundingClientRect();return el.contains(document.elementFromPoint(b.x+b.width/2,b.y+b.height/2))})()');
  const tap=async s=>{await wait(s);await frames();await until(()=>reachable(s),'reachable '+s);await mouseClick(s)};
  const click=(root,name)=>tap(btn(root,name)+':not(:disabled)');
  const value=(tab,ref,expected)=>gridValue(tab,ref,String(expected));
  const edit=async()=>{
    if(!await present('.worksheet-formula-editing'))await tap('.document-mode'+label('编辑'));
    await tap(ribbon+'[data-office-tab="data"]');await frames();
  };
  const action=async name=>{
    const direct=command(name);await frames();
    if(await reachable(direct))return tap(direct);
    const group=await evaluate(ui(direct)+'?.closest(".office-tool-group")?.nextElementSibling?.ariaLabel');
    assert.ok(group,'Missing ribbon group for '+name);
    const trigger=ribbon+'.office-group-trigger'+label(group);
    if(await reachable(trigger))await tap(trigger);
    else{await tap(ribbon+'button'+label('更多功能组'));await tap(menu(group))}
    await tap('.office-group-popup .office-action'+label(name));
  };
  const obtain=async name=>{await action('获取数据');await tap(menu(name))};
  const next=async(before,reason)=>{
    const after=await until(async()=>{const current=await status();return current.revision!==before.revision&&current},reason);
    assert.equal(after.cursor,before.cursor+1,reason);
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision==='+JSON.stringify(String(after.revision))),'paint '+reason);
    await frames();
  };
  const choose=async(name,directory=false)=>{
    const address=picker+' .path-picker-toolbar input';await wait(address);
    const path=join(project,name),dir=directory?path:dirname(path);
    await evaluate('(()=>{const address='+ui(address)+';address.value='+JSON.stringify(dir)+';address.form.requestSubmit()})()');
    await until(async()=>await get(address,'title')===dir&&await present(picker+' .path-picker-list[aria-busy="false"]'),'loaded '+basename(dir));
    if(!directory)await hit('authorize '+name,picker+' .path-picker-row[data-path='+JSON.stringify(path)+']');
    await tap(picker+' .path-picker-accept:not(:disabled)');await gone(picker);
  };
  const change=async(selector,value)=>{
    await wait(selector);await valueOf(selector,value);await frames();
    assert.equal(await get(selector,'value'),value,selector);
  };
  const gridRows=()=>evaluate('Array.from('+ui(editor+' tbody')+'.rows,r=>Array.from(r.cells,c=>c.textContent).slice(1))');
  const menuOpen=async()=>{await click(editor,'输出数据');await wait(btn(editor,'其他输出方式'))};
  const output=async()=>{
    const before=await status();
    await menuOpen();await click(editor,'输出到新工作表');await gone(editor);
    await next(before,'query output');
  };
  return {status,bytes,get,present,wait,gone,frames,tap,click,value,edit,action,obtain,next,choose,change,gridRows,
    menuOpen,output,grid,importer,editor,btn,input,sel};
}

async function exercise(context){
  const {openOffice,saveDocument,reopenSavedOffice,project,ui,until,evaluate,shot,savedChecklistSamples,resize}=context;
  const {status,bytes,get,present,wait,gone,frames,tap,click,value,edit,action,obtain,next,choose,change,gridRows,
    menuOpen,output}=queryDesktopControls(context);
  const trace={inputs:Object.fromEntries(fixtures.map(([sample,name])=>[sample,sha(bytes(name))])),saves:{},screens:[]};
  const archive=()=>{if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'queries.json'),JSON.stringify(trace,null,2)+'\n')};
  const pic=async name=>{
    await frames();await shot('q-'+name);
    trace.screens.push(name);archive();console.log('query '+name);
  };
  const save=async name=>{
    await saveDocument();
    const data=bytes(workbook),parts=unzipSync(data),book=strFromU8(parts['xl/workbook.xml']);
    const state=await status();
    const sheets=[...book.matchAll(/<(?:\w+:)?sheet\b[^>]*\bname="([^"]+)"/gu)].map(m=>m[1]);
    trace.saves[name]={sha256:sha(data),cursor:state.cursor,revision:state.revision,sheets};
    assert.ok(sheets.includes(sheet));
    assert.ok(sheets.includes('Readings')&&sheets.includes('Archive'));
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,name+'.xlsx'),data);
    await pic(name);
  };
  const managerClose=async()=>{await click(manager,'关闭');await gone(manager)};
  const selectSource=async path=>{
    await action('数据管理');await wait(manager);await click(manager,'更改源');
    await choose(path);await wait(manager);
    await until(async()=>String(await get(manager)).includes(join(project,path)),'the explicit local source is registered');
    await managerClose();
  };
  const refresh=async(all,expected)=>{
    const before=await status();
    await action('全部刷新');await tap(menu(all?'全部刷新(A)':'刷新数据(R)'));
    await wait(report);await pic(all?'refresh-all':'refresh-one');
    await click(report,'刷新');await next(before,'refresh '+expected);
    await pic(all?'all-report':'one-report');await click(report,'关闭');await gone(report);
    await value(sheet,'B3',expected);
  };

  await resize(1920,1050);await openOffice(workbook,grid);await edit();
  const before=await status();
  await action('数据管理');await wait(manager);await pic('none');await managerClose();
  await action('全部刷新');await wait(menu('刷新数据(R)'));
  assert.equal(await get(menu('刷新数据(R)'),'disabled'),true);
  await pic('disabled');await tap(menu('全部刷新(A)'));await wait(report);await pic('empty-refresh');
  await click(report,'关闭');await gone(report);
  await action('获取数据');await wait(menu('从文件获取(F)…'));await pic('menu');
  await tap(menu('从文件获取(F)…'));await wait(picker);await click(picker,'取消');await gone(picker);
  assert.equal((await status()).revision,before.revision);

  await obtain('从文件获取(F)…');await choose(source);
  await wait(input(importer,'标题行'));await wait(input(importer,'第 3 列'));await pic('first');
  await change(input(importer,'标题行'),'2');
  await tap(input(importer,'全选列'));
  for(let i=1;i<=3;i++)await tap(input(importer,'第 '+i+' 列'));
  assert.equal(await evaluate(ui(importer)+'.querySelectorAll("thead input:checked").length'),3);
  await pic('selection');await click(importer,'导入');await wait(editor);await gone(importer);
  await pic('editor');await wait(btn(editor,'选择列 · Flow'));
  const initial=await gridRows();
  assert.deepEqual(initial,[['Oak','10','Morning'],['Cedar','20','Afternoon'],['Pine','30','Morning'],
    ['Maple','40','Evening'],['Spare','55','Afternoon']]);
  assert.ok(await evaluate(ui(editor)+'.scrollWidth<='+ui(editor)+'.clientWidth+1'));
  await click(editor,'选择列 · Flow');await change(sel(editor,'数据类型'),'text');
  await wait(btn(editor,'删除步骤 · 1'));await pic('type');
  await click(editor,'立即更新');await until(async()=>/手动更新/u.test(await get(editor+' .sheet-query-updated')),'reloaded preview');
  assert.deepEqual(await gridRows(),initial);
  await pic('preview-refresh');await click(editor,'删除步骤 · 1');await gone(btn(editor,'删除步骤 · 1'));
  await menuOpen();await pic('output-menu');await click(editor,'其他输出方式');await wait(options);
  const placement=sel(options,'输出位置 · '+sheet);
  await pic('placement');
  const existing=await get(placement,'options[1].value');
  await change(placement,existing);await wait(input(options,'起始单元格 · '+sheet));
  await pic('existing');await click(options,'输出');
  await until(async()=>!!await get(options+' [role=status]'),'collision feedback');
  await pic('collision');await click(options,'取消');await gone(options);
  assert.equal((await status()).revision,before.revision);
  await output();await value(sheet,'B3',20);await save('getbook');

  await selectSource('v2/'+source);await refresh(false,215);await save('getfresh');
  await selectSource('v3/'+source);await refresh(true,330);await save('getall');
  await obtain('从表格/区域获取(T)…');await wait(editor);await pic('same');await output();
  await value(same,'B3',330);await save('getsame');
  await obtain('从文件夹获取(J)…');await choose(folder,true);
  await wait(importer+'[data-step=filter]');await pic('files');
  await click(importer,'选择合并工作表');await wait(importer+'[data-step=merge]');await wait(importer+' .query-import-grid');
  await pic('merged');await click(importer,'开始合并');await wait(editor);await gone(importer);
  await pic('folder');
  assert.deepEqual(await gridRows(),[['east.csv','B1','East','3'],['east.csv','B2','Pier','4'],
    ['west.csv','A1','Bay, West','10'],['west.csv','A2','Reef','0']]);
  await output();await value(combined,'C4','Bay, West');await value(combined,'D5',0);await save('getfolderout');

  await obtain('跨工作簿连接(O)…');await wait(manager);await pic('connections');
  const wizard='.sheet-connection-wizard[open]';
  const properties='.sheet-connection-properties[open]';
  const completeText=async prefix=>{
    await wait(sel(wizard,'编码'));await change(sel(wizard,'编码'),'utf-8');
    await pic(prefix+'csv');
    for(let n=1;n<=3;n++){
      await click(wizard,'下一步(N)');
      await wait(wizard+'[data-step="'+n+'"]');
      await pic(prefix+'wizard'+n);
    }
    assert.match(await get(wizard),/Bay, West|East/u);
    await click(wizard,'完成(F)');await gone(wizard);
  };
  const prev=await status();
  const failure='.sheet-connection-error[open]';
  await click(manager,'添加(A)…');await choose(source);await wait(failure);
  await pic('unsupported-book');await click(failure,'取消');await gone(failure);await wait(manager);
  assert.equal((await status()).revision,prev.revision);
  await click(manager,'添加(A)…');await choose(source);await wait(failure);
  await click(failure,'从文件获取');await gone(failure);await wait(importer+' .query-import-grid');
  await pic('cross-book');await click(importer,'取消');await gone(importer);
  assert.equal((await status()).revision,prev.revision);
  await obtain('跨工作簿连接(O)…');await wait(manager);
  await click(manager,'添加(A)…');await choose(folder+'/west.csv');await wait(wizard);
  await click(wizard,'取消');await gone(wizard);assert.equal((await status()).revision,prev.revision);
  await click(manager,'添加(A)…');await choose(folder+'/west.csv');
  await completeText('');
  await next(prev,'connection only');await wait(btn(manager,'属性(P)…'));await pic('only');
  await click(manager,'属性(P)…');await wait(properties);
  await pic('properties');await click(properties,'浏览(B)…');await wait(picker);
  await click(picker,'取消');await gone(picker);
  assert.ok((await get(properties)).includes('west.csv'));
  await click(properties,'取消');await gone(properties);await managerClose();await save('getconn');
  assert.deepEqual(trace.saves.getconn.sheets,trace.saves.getfolderout.sheets);
  await reopenSavedOffice(workbook,grid);
  await value(combined,'C4','Bay, West');await value(combined,'D5',0);
  await value(same,'B3',330);await value(sheet,'B3',330);await edit();
  await action('数据管理');await wait(manager);await pic('reopen');await managerClose();
  await tap(grid+' td[data-cell="B3"]');
  await selectSource('v3/'+source);
  const saved=await status(),original=sha(bytes(workbook));
  assert.equal(original,trace.saves.getconn.sha256);
  const activeSource=join(project,'v3',source);
  // Only move the authorized fixture copy inside this desktop test's own temporary project.
  const offline=activeSource+'.offline';
  renameSync(activeSource,offline);
  try{
    await action('全部刷新');await tap(menu('刷新数据(R)'));
    await wait(report);await click(report,'刷新');
    await until(async()=>/刷新完成\s+0\s*\/\s*1/u.test(await get(report+' [role=status]')),'failed single refresh');
    assert.match(await get(report),/Station values.*保留原数据/u);
    await pic('missing-source');await click(report,'关闭');await gone(report);
    await value(sheet,'B3',330);await value(same,'B3',330);await value(combined,'D5',0);
    const current=await status();
    assert.equal(current.cursor,saved.cursor);assert.equal(current.revision,saved.revision);
    assert.equal(current.dirty,false);assert.equal(sha(bytes(workbook)),original);
    trace.failedRefresh={retainedValue:330,revision:current.revision,cursor:current.cursor,sha256:original};
    archive();
  }finally{
    renameSync(offline,activeSource);
  }
  // Keep the six saved stages intact. Reuse the authorization above and
  // replace the test copy in place, without choosing a different path.
  await value(sheet,'B3',330);await tap(grid+' td[data-cell="B3"]');
  const overwriteAndRead=async expected=>{
    const prior=await status();
    await action('全部刷新');await tap(menu('刷新数据(R)'));await wait(report);await click(report,'刷新');
    await next(prior,'same-path refresh '+expected);
    await until(async()=>/刷新完成\s+1\s*\/\s*1/u.test(await get(report+' [role=status]')),'refreshed replaced source');
    await click(report,'关闭');await gone(report);await value(sheet,'B3',expected);await pic('same-path-'+expected);
    assert.equal(sha(bytes(workbook)),original);
  };
  const finalSource=bytes('v3/'+source);
  try{
    writeFileSync(activeSource,bytes('v2/'+source));
    await overwriteAndRead(215);
  }finally{
    writeFileSync(activeSource,finalSource);
  }
  await overwriteAndRead(330);
  trace.samePath={values:[330,215,330],sha256:original};archive();
  await obtain('跨工作簿连接(O)…');await wait(btn(manager,'属性(P)…'));
  const previous=await status();
  await click(manager,'属性(P)…');await wait(properties);
  await click(properties,'浏览(B)…');await choose(folder+'/east.csv');await completeText('east-');
  await until(async()=>String(await get(properties)).includes('east.csv'),'east.csv selected in connection properties');
  assert.equal((await status()).revision,previous.revision);
  await pic('rebind');await click(properties,'确认');await gone(properties);
  await next(previous,'apply source change');
  await until(async()=>String(await get(manager)).includes('east.csv'),'confirmed east.csv');
  await pic('rebound');await managerClose();
  await saveDocument();
  const updated=bytes(workbook);
  const xml=strFromU8(unzipSync(updated)['xl/connections.xml']);
  assert.ok(xml.includes('east.csv')&&!xml.includes(project));
  trace.rebound={sha256:sha(updated),revision:(await status()).revision};
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'rebound.xlsx'),updated);
  archive();
  for(const [sample,path] of fixtures.slice(1))assert.equal(sha(bytes(path)),trace.inputs[sample]);
  console.log('Local queries passed');
}
