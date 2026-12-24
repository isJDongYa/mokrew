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
import {readFileSync,writeFileSync,copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import {strFromU8,unzipSync} from 'fflate';

const west='west-main.xlsx',pivot='pivot-main.xlsx',source='bxgrp16out.xlsx',station='Station values';
const fixtures=[['frdel.xlsx',west],['frdel.xlsx',pivot],['bxgrp16dir/west.csv','west.csv'],['refresh330.xlsx',source]];
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
export const queryOutputsFixtures=fixtures.map(([sample,name])=>({name,create(path){
  const base=process.env.MOKREW_XLSX_QUERY_SAMPLES;
  assert.ok(base,'Set MOKREW_XLSX_QUERY_SAMPLES to local-queries-20261216/external');
  copyFileSync(join(base,sample),path);
}}));
const ribbon='.document-ribbon:not([hidden]) ',grid='.worksheet-grid:not([hidden])';
const editor='.sheet-query-editor[open]',options='.sheet-query-output[open]',importer='.sheet-query-import[open]';
const picker='.path-picker[open]',action='.sheet-query-action[open]';
const label=name=>'[aria-label='+JSON.stringify(name)+']';
const button=(area,name)=>area+' button'+label(name);
const field=(area,name,type='select')=>area+' '+type+label(name);
const menu=name=>'[role^=menuitem]'+label(name);
const original=[['Key','Name','Qty'],['A1','Bay, West',10],['A2','Reef',0]];
const sorted=[original[0],original[2],original[1]];
const report=[['Stage','求和项:Flow'],['Afternoon',385],['Evening',40],['Morning',40],['总计',465]];

export async function checkQueryOutputs(context){
  try{await exercise(context)}
  catch(error){
    await context.shot('qo-failure').catch(()=>{});
    const warnings=await context.evaluate('[...document.querySelectorAll("dialog[open] [role=status]")].map(e=>e.textContent).filter(Boolean)').catch(()=>[]);
    if(warnings.length)console.log('Query outputs',warnings);
    throw error;
  }
}

async function exercise({openOffice,activeDocument,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,
    mouseClick,valueOf,toggleMax,resize,project,savedChecklistSamples,host,ui,gridValue}){
  const bytes=name=>readFileSync(join(project,name));
  const trace={inputs:Object.fromEntries(fixtures.map(([key,name])=>[key,hash(bytes(name))])),saves:{},screens:[]};
  assert.equal(hash(bytes(west)),hash(bytes(pivot)));
  const saveTrace=()=>{if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'outputs.json'),JSON.stringify(trace,null,2)+'\n')};
  const state=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const get=(selector,prop='textContent')=>evaluate(ui(selector)+'?.'+prop);
  const visible=s=>evaluate('!!'+ui(s)+'?.getClientRects().length');
  const wait=s=>until(()=>visible(s),'visible '+s);
  const gone=s=>until(async()=>!await visible(s),'closed '+s);
  const frames=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const canTap=s=>evaluate('(()=>{const el='+ui(s)+';if(!el)return false;const r=el.getBoundingClientRect();return el.contains(document.elementFromPoint(r.x+r.width/2,r.y+r.height/2))})()');
  const tap=async s=>{await wait(s);await frames();await until(()=>canTap(s),'reachable '+s);await mouseClick(s)};
  const click=(area,name)=>tap(button(area,name)+':not(:disabled)');
  const change=async(selector,v)=>{
    await wait(selector);await valueOf(selector,v);await frames();
    assert.equal(await get(selector,'value'),v,selector);
  };
  const pic=async name=>{
    await frames();await shot('qo-'+name);trace.screens.push(name);saveTrace();console.log('query output '+name);
  };
  const open=async name=>{
    await openOffice(name,grid);
    if(!await visible('.worksheet-formula-editing'))await tap('.document-mode'+label('编辑'));
    await tap(ribbon+'[data-office-tab="data"]');
  };
  const obtain=async item=>{
    const data=ribbon+'.office-action'+label('获取数据');await frames();
    if(await canTap(data))await tap(data);
    else{
      const group=await evaluate(ui(data)+'?.closest(".office-tool-group")?.nextElementSibling?.ariaLabel');
      assert.ok(group);
      const trigger=ribbon+'.office-group-trigger'+label(group);
      if(await canTap(trigger))await tap(trigger);
      else{await tap(ribbon+'button'+label('更多功能组'));await tap(menu(group))}
      await tap('.office-group-popup .office-action'+label('获取数据'));
    }
    await tap(menu(item));
  };
  const choose=async name=>{
    const address=picker+' .path-picker-toolbar input';
    await wait(address);
    await evaluate('(()=>{const a='+ui(address)+';a.value='+JSON.stringify(project)+';a.form.requestSubmit()})()');
    await until(async()=>await get(address,'title')===project&&await visible(picker+' .path-picker-list[aria-busy="false"]'),'authorized source');
    await hit('pick '+name,picker+' .path-picker-row[data-path='+JSON.stringify(join(project,name))+']');
    await tap(picker+' .path-picker-accept:not(:disabled)');await gone(picker);await wait(importer);
  };
  const loadOptions=async()=>{
    await click(editor,'输出数据');await click(editor,'其他输出方式');await wait(options);
  };
  const mutate=async (reason,run,delta=1)=>{
    const before=await state();await run();
    const after=await until(async()=>{const now=await state();return now.revision!==before.revision&&now},reason);
    assert.equal(after.cursor,before.cursor+delta,reason);
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision==='+JSON.stringify(String(after.revision))),'paint '+reason);
    await frames();
  };
  const load=async()=>{
    await mutate('data output',()=>click(options,'输出'));await gone(options);await gone(editor);
  };
  const history=async undo=>mutate(undo?'undo':'redo',()=>click('.office-quick-actions',undo?'撤销':'重做'),undo?-1:1);
  const save=async(doc,name,sheets)=>{
    await saveDocument();
    const data=bytes(doc),zip=unzipSync(data),book=strFromU8(zip['xl/workbook.xml']);
    const actual=[...book.matchAll(/<(?:\w+:)?sheet\b[^>]*\bname="([^"]+)"/gu)].map(m=>m[1]);
    assert.deepEqual(actual,sheets);
    const {cursor,revision}=await state();
    trace.saves[name]={sha256:hash(data),cursor,revision,sheets};
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,name+'.xlsx'),data);
    await pic(name);
    return zip;
  };
  const region=async(sheet,addresses,matrix,row)=>{
    for(const [i,cells] of matrix.entries())for(const [j,expected] of cells.entries())
      await gridValue(sheet,addresses[j]+String(row+i),String(expected));
  };
  const westAt=matrix=>region('Readings','MNO',matrix,4);
  const reportAt=()=>region(station,'AB',report,1);
  await resize(1920,1050);await open(west);
  const initial=await state();
  await obtain('查询编辑器(Y)…');await wait(editor+' .sheet-query-empty');
  assert.equal(await get(button(editor,'输出数据'),'disabled'),true);
  await pic('empty');await click(editor,'获取数据');await pic('add');
  await click(editor,'从文件获取(F)…');await choose('west.csv');await gone(editor);
  await wait(field(importer,'编码'));await change(field(importer,'编码'),'utf-8');
  await change(field(importer,'分隔符'),',');await wait(importer+' .query-import-grid');
  await pic('text');await click(importer,'导入');await gone(importer);
  await wait(button(editor,'选择列 · Qty'));await pic('editor');
  await loadOptions();
  const destination=field(options,'输出位置 · west');
  const id=await evaluate('[...'+ui(destination)+'.options].find(o=>o.textContent==="Readings")?.value');
  assert.ok(id);await change(destination,id);
  await change(field(options,'起始单元格 · west','input'),'M4');await pic('existing');
  assert.equal((await state()).revision,initial.revision);
  await load();await westAt(original);await save(west,'west',['Readings','Archive']);
  await obtain('查询编辑器(Y)…');await wait(button(editor,'west'));
  await wait(button(editor,'选择列 · Qty'));await click(editor,'west');
  await click(editor,'选择列 · Qty');await pic('active');
  await click(editor,'排序');await change(field(action,'排序方式'),'asc');await pic('sort');
  await click(action,'确定');await wait(button(editor,'删除步骤 · 1'));await pic('sorted-preview');
  await mutate('update the existing result',()=>click(editor,'更新原表'));await gone(editor);
  await westAt(sorted);await save(west,'sorted',['Readings','Archive']);
  await history(true);await westAt(original);await pic('undo');
  await history(false);await westAt(sorted);await pic('redo');
  assert.equal((await state()).dirty,false);
  await reopenSavedOffice(west,grid);await westAt(sorted);await pic('sorted-reopened');
  assert.equal(hash(bytes(west)),trace.saves.sorted.sha256);
  await toggleMax(false);await open(pivot);
  await obtain('从文件获取(F)…');await choose(source);await wait(field(importer,'第 3 列','input'));
  await change(field(importer,'标题行','input'),'2');await tap(field(importer,'全选列','input'));
  for(let i=1;i<=3;i++)await tap(field(importer,'第 '+i+' 列','input'));
  await pic('projection');await click(importer,'导入');await gone(importer);
  await wait(button(editor,'选择列 · Flow'));await loadOptions();
  await change(field(options,'输出为 · '+station),'pivot');
  await change(field(options,'行字段 · '+station),'Stage');
  await change(field(options,'值字段 · '+station),'Flow');
  await change(field(options,'值汇总方式 · '+station),'sum');
  assert.equal(await get(field(options,'列字段 · '+station),'value'),'');
  await pic('pivot-fields');await load();await reportAt();
  const zip=await save(pivot,'pivot',[station,'Readings','Archive']);
  const cache=Object.keys(zip).filter(name=>/^xl\/pivotCache\/[^/]+\.xml$/u.test(name)&&strFromU8(zip[name]).includes('<cacheSource'));
  assert.equal(cache.length,1);assert.match(strFromU8(zip[cache[0]]),/<cacheSource type="external" connectionId="1"/u);
  assert.ok(!Object.keys(zip).some(name=>name.startsWith('xl/queryTables/')));
  await reopenSavedOffice(pivot,grid);await reportAt();await pic('pivot-reopened');
  assert.equal(hash(bytes(pivot)),trace.saves.pivot.sha256);
  for(const [key,name] of fixtures.slice(2))assert.equal(hash(bytes(name)),trace.inputs[key]);
  console.log('Query outputs passed');
}
