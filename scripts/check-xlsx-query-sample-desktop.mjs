import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
import {localQueryFixtures,queryDesktopControls} from './check-xlsx-local-queries-desktop.mjs';

const book='frdel.xlsx',second='sample-off.xlsx',folder='bxgrp16dir';
const sample='转换示例文件-'+folder,combined='合并结果-'+folder;
const east=[['B1','East','3'],['B2','Pier','4']],west=[['A1','Bay, West','10'],['A2','Reef','0']];
const full=[...east.map(row=>['east.csv',...row]),...west.map(row=>['west.csv',...row])];
const sha=data=>createHash('sha256').update(data).digest('hex');
const original=localQueryFixtures.find(f=>f.name===book);
export const querySampleFixtures=[original,{...original,name:second},...localQueryFixtures.filter(f=>f.name.startsWith(folder+'/'))];

export async function checkQuerySample(context){
  try{await exercise(context)}
  catch(error){await context.shot('qs-failure').catch(()=>{});throw error}
}

async function exercise(context){
  const {openOffice,saveDocument,reopenSavedOffice,toggleMax,ui,until,evaluate,shot,savedChecklistSamples,resize}=context;
  const {status,bytes,get,wait,gone,frames,tap,click,value,edit,obtain,choose,change,gridRows,output,
    grid,importer,editor,btn,input,sel}=queryDesktopControls(context);
  const trace={inputs:Object.fromEntries(querySampleFixtures.map(f=>[f.name,sha(bytes(f.name))])),
    saves:{},cancel:{},previews:{},screens:[]};
  assert.equal(trace.inputs[book],trace.inputs[second]);
  const pic=async name=>{
    await frames();await shot('qs-'+name);trace.screens.push(name);
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'samples.json'),JSON.stringify(trace,null,2)+'\n');
    console.log('query sample '+name);
  };
  const state=async name=>{
    const {cursor,revision,dirty}=await status();
    return {cursor,revision,dirty,sha256:sha(bytes(name))};
  };
  const cancel=async(root,action,stage,name,before)=>{
    await click(root,action);await gone(root);await frames();
    const after=await state(name);assert.deepEqual(after,before);
    trace.cancel[stage]={before,after};await pic(stage);
  };
  const selector=sel(importer,'示例文件'),example=input(importer,'输出转换示例文件'),skip=input(importer,'跳过出错文件');
  const checkImport=async(file,on)=>{
    await wait(importer+'[data-step=merge]');await wait(importer+' .query-import-grid tbody tr[data-row]');
    assert.equal(await get(selector,'value'),file);
    assert.equal(await get(example,'checked'),on);
    assert.equal(await get(skip,'checked'),false);
    const rows=await evaluate('Array.from('+ui(importer+' tbody')+'.rows,r=>Array.from(r.cells,c=>c.textContent).slice(1))');
    assert.deepEqual(rows,file==='west.csv'?west:east);
  };
  const selectWest=async(on,first=false)=>{
    await obtain('从文件夹获取(J)…');await choose(folder,true);
    await wait(importer+'[data-step=filter]');await click(importer,'选择合并工作表');
    await checkImport('east.csv',true);
    if(first)await pic('east');
    await change(selector,'west.csv');
    if(!on)await tap(example);
    await checkImport('west.csv',on);
  };
  const preview=async(stage,tab,kind,qty)=>{
    await wait(btn(editor,tab)+'[aria-pressed=true][data-kind='+kind+']');
    await wait(btn(editor,'选择列 · Qty')+':not(:disabled)');
    const rows=await gridRows();
    const types=await evaluate('Array.from('+ui(editor+' tbody')+'.rows,r=>r.cells[r.cells.length-1].dataset.kind)');
    assert.deepEqual(rows,tab===sample?west:full);assert.deepEqual(types,rows.map(()=>qty));
    trace.previews[stage]={tab,kind,rows,types};await pic(stage);
  };
  const combine=async(on,stage)=>{
    await click(importer,'开始合并');await wait(editor);await gone(importer);
    const tabs=await evaluate('Array.from('+ui(editor)+'.querySelectorAll("button[data-kind=new]"),el=>el.ariaLabel)');
    assert.deepEqual(tabs,on?[sample,combined]:[combined]);
    await preview(stage,combined,'new','number');
  };
  const verifyGrid=async on=>{
    if(on){await value(sample,'B2','Bay, West');await value(sample,'C3',0)}
    else assert.equal(await evaluate('!!'+ui('.worksheet-tab[aria-label="'+sample+'"]')),false);
    await value(combined,'C4','Bay, West');await value(combined,'D5',0);
  };
  const save=async(name,stage,on)=>{
    await output();await verifyGrid(on);await saveDocument();
    const data=bytes(name),parts=unzipSync(data),xml=strFromU8(parts['xl/workbook.xml']);
    const sheets=[...xml.matchAll(/<(?:\w+:)?sheet\b[^>]*\bname="([^"]+)"/gu)].map(m=>m[1]);
    assert.deepEqual(sheets,[combined,...on?[sample]:[],'Readings','Archive']);
    const queries=Object.keys(parts).filter(n=>/^xl\/queryTables\/queryTable\d+\.xml$/u.test(n));
    assert.equal(queries.length,on?2:1);
    trace.saves[stage]={...await state(name),sheets,queries};
    assert.equal(trace.saves[stage].cursor,1);assert.equal(trace.saves[stage].dirty,false);
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,stage+'.xlsx'),data);
    await pic(stage);
  };

  await resize(1920,1050);await openOffice(book,grid);await edit();
  const initial=await state(book);
  await selectWest(false,true);await pic('west-off');
  await click(importer,'上一步');await wait(importer+'[data-step=filter]');
  await click(importer,'选择合并工作表');await checkImport('west.csv',false);await pic('back');
  await tap(skip);assert.equal(await get(skip,'checked'),true);await pic('skip');
  await click(importer,'取消');await wait(importer+'[data-step=filter]');
  assert.deepEqual(await state(book),initial);await pic('back-by-cancel');
  await cancel(importer,'取消','merge-cancel',book,initial);

  await selectWest(true);await pic('west-on');await combine(true,'both');
  await click(editor,sample);await preview('west',sample,'new','string');
  await click(editor,combined);await preview('combined',combined,'new','number');
  await save(book,'sample-on',true);

  const saved=await state(book);
  await obtain('查询编辑器(Y)…');await wait(editor);
  await preview('existing',combined,'existing','number');
  await click(editor,'选择列 · Qty');await change(sel(editor,'数据类型'),'text');
  await wait(btn(editor,'删除步骤 · 1'));
  await click(editor,sample);await preview('existing-west',sample,'existing','string');
  await click(editor,combined);await preview('existing-changed',combined,'existing','string');
  await wait(btn(editor,'删除步骤 · 1'));
  await cancel(editor,'关闭','discard-edit',book,saved);
  await reopenSavedOffice(book,grid);await verifyGrid(true);await pic('reopen-on');

  await toggleMax(false);await openOffice(second,grid);await edit();
  const fresh=await state(second);
  await selectWest(false);await combine(false,'only-preview');
  await cancel(editor,'关闭','discard-new',second,fresh);
  await selectWest(false);await pic('west-only');await combine(false,'only');
  await save(second,'sample-off',false);
  await reopenSavedOffice(second,grid);await verifyGrid(false);await pic('reopen-off');
  for(const path of ['east.csv','west.csv'])assert.equal(sha(bytes(folder+'/'+path)),trace.inputs[folder+'/'+path]);
  console.log('Query samples passed');
}
