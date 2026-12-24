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
import {writeFileSync} from 'node:fs';
import {join,posix} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
import {queryOutputsFixtures} from './check-xlsx-query-outputs-desktop.mjs';
import {queryDesktopControls} from './check-xlsx-local-queries-desktop.mjs';

const book='pivot-main.xlsx',source='bxgrp16out.xlsx',station='Station values',pivot=station+' (2)';
const original="'Station values'!$A$1:$C$6",sheets=[station,'Readings','Archive'];
const rows=[['Valve','Flow','Stage'],['Oak',10,'Morning'],['Cedar',330,'Afternoon'],
  ['Pine',30,'Morning'],['Maple',40,'Evening'],['Spare',55,'Afternoon']];
const preview=rows.slice(1).map(row=>row.map(String));
const totals=[['Stage','求和项:Flow'],['Afternoon',385],['Evening',40],['Morning',40],['总计',465]];
const sha=data=>createHash('sha256').update(data).digest('hex');
export const queryRetargetFixtures=queryOutputsFixtures.filter(f=>f.name===book||f.name===source);

export async function checkQueryRetarget(context){
  try{await exercise(context)}
  catch(error){
    await context.shot('qr-failure').catch(()=>{});
    const warnings=await context.evaluate('[...document.querySelectorAll("dialog[open] [role=status]")].map(e=>e.textContent).filter(Boolean)').catch(()=>[]);
    if(warnings.length)console.log('Query retarget',warnings);
    throw error;
  }
}

async function exercise(context){
  const {openOffice,saveDocument,reopenSavedOffice,ui,until,evaluate,valueOf,shot,savedChecklistSamples,resize}=context;
  const {status,bytes,get,wait,gone,frames,tap,click,value,edit,action:ribbon,obtain,next,choose,change,gridRows,output,menuOpen,
    grid,importer,editor,btn,input,sel}=queryDesktopControls(context);
  const trace={inputs:{'frdel.xlsx':sha(bytes(book)),'refresh330.xlsx':sha(bytes(source))},saves:{},history:{},unchanged:{},screens:[]};
  const pic=async name=>{
    await frames();await shot('qr-'+name);trace.screens.push(name);
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'retarget.json'),JSON.stringify(trace,null,2)+'\n');
    console.log('query retarget '+name);
  };
  const state=async()=>{
    const {cursor,revision,dirty}=await status();
    return {cursor,revision,dirty,sha256:sha(bytes(book))};
  };
  const preserve=async(name,before)=>{
    await frames();
    const after=await state();assert.deepEqual(after,before);trace.unchanged[name]={before,after};
    await pic(name);
  };
  const inspect=async(name,kind)=>{
    const id=await context.activeDocument();
    const model=await context.host.runtime.dispatch('document.preview',{id,view:'workbench'});
    const {sheets:views,sources}=model.content.workbook;
    const reports=views.flatMap(v=>v.pivotReports??[]);
    const sight={sheets:views.map(v=>v.name),sources,
      reports:reports.map(r=>({id:r.id,reference:r.reference,localQuery:r.localQuery,measures:r.measureCount}))};
    (trace.projection??={})[name]=sight;
    console.log('Query projection',name,JSON.stringify(sight));
    assert.equal(sources.connections,1);
    assert.equal(sources.queries,kind==='table'?1:0);
    assert.deepEqual(sight.sheets,kind==='table'?sheets:[pivot,...sheets]);
    assert.equal(reports.length,kind==='table'?0:1);
    if(reports.length){
      assert.equal(reports[0].localQuery,true);
      assert.equal(reports[0].measureCount,kind==='both'?1:0);
    }
  };
  const history=async(name,undo=true)=>{
    const before=await status();
    await click('.office-quick-actions',undo?'撤销':'重做');
    const after=await until(async()=>{const current=await status();return current.revision!==before.revision&&current},name);
    assert.equal(after.cursor,before.cursor+(undo?-1:1));
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision==='+JSON.stringify(String(after.revision))),'paint '+name);
    await frames();
    trace.history[name]=await state();
  };
  const region=async(sheet,cols,start,matrix)=>{
    for(const [r,row] of matrix.entries())for(const [j,v] of row.entries())await value(sheet,cols[j]+(start+r),v);
  };
  const originalAt=()=>region(station,'ABC',1,rows);
  const resultAt=()=>region(pivot,'AB',1,totals);
  const emptyAt=()=>region(station,'ABC',1,rows.map(row=>row.map(()=>'')));
  let initialBytes;
  const save=async(stage,expected,queries)=>{
    const prior=await state();
    await saveDocument();
    const data=bytes(book),zip=unzipSync(data);
    if(stage==='existing')initialBytes=data;
    const actual=[...strFromU8(zip['xl/workbook.xml']).matchAll(/<(?:\w+:)?sheet\b[^>]*\bname="([^"]+)"/gu)].map(m=>m[1]);
    assert.deepEqual(actual,expected);
    const connections=strFromU8(zip['xl/connections.xml']);
    assert.equal((connections.match(/<(?:\w+:)?connection\s/gu)||[]).length,1);
    assert.ok(connections.includes(source));
    assert.equal(Object.keys(zip).filter(n=>/^xl\/queryTables\/queryTable\d+\.xml$/u.test(n)).length,queries);
    const saved=await state();
    // I19 is an explicit frozen-pane selection on Readings. The first save
    // commits it separately from the output. Moving onto Readings also saves M4.
    const cursor=({existing:1,stageonly:3,flowonly:3,retarget:4})[stage]??2;
    assert.equal(saved.dirty,false);
    assert.equal(prior.cursor,cursor+Number(stage!=='existing'));
    const pane=Object.entries(zip).filter(([name])=>/^xl\/worksheets\/sheet\d+\.xml$/u.test(name))
      .flatMap(([,part])=>[...strFromU8(part).matchAll(/<(?:\w+:)?selection\b[^>]*pane="bottomRight"[^>]*>/gu)].map(m=>m[0]));
    assert.equal(saved.cursor,cursor+1+Number(stage==='moved'));
    const active=stage==='moved'?'M4':'I19';
    assert.equal(pane.length,1);
    assert.ok(pane[0].includes('activeCell="'+active+'"')&&pane[0].includes('sqref="'+active+'"'),
      'Persist the active cell on the frozen Readings sheet');
    trace.saves[stage]={...saved,sheets:actual,queries};
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,stage+'.xlsx'),data);
    await pic(stage);
    return zip;
  };
  const options='.sheet-query-output[open]',warning='.sheet-query-confirm[open]',action='.sheet-query-action[open]';
  const type=sel(options,'输出为 · '+station),position=sel(options,'输出位置 · '+station),start=input(options,'起始单元格 · '+station);
  const openEditor=async()=>{
    await obtain('查询编辑器(Y)…');await wait(btn(editor,station)+'[data-kind=existing]');
    await wait(btn(editor,'选择列 · Stage')+':not(:disabled)');
    assert.deepEqual(await gridRows(),preview);
  };
  const openOptions=async()=>{
    await menuOpen();await click(editor,'其他输出方式');await wait(type);
    assert.equal(await get(type,'value'),'table');assert.equal(await get(position,'value'),original);
  };
  const propose=async(control,nextValue)=>{
    await valueOf(control,nextValue);await wait(warning);
    assert.ok((await get(warning)).includes(original));
    assert.equal(await get(type,'value'),'table');assert.equal(await get(position,'value'),original);
  };
  const confirm=async(control,nextValue)=>{
    await propose(control,nextValue);
    await click(warning,'继续切换');await gone(warning);
    assert.equal(await get(control,'value'),nextValue);
  };
  const apply=async reason=>{
    const before=await status();
    await click(options,'输出');await gone(options);await gone(editor);await next(before,reason);
  };
  const names='.worksheet-formula-editing > input:first-child';
  const dock='.sheet-query-fields.sheet-pivot-dock',place='.sheet-query-placeholder';
  const point=async cell=>{await context.pressEnter(names,cell);await wait(grid+' td[data-cell="'+cell+'"].worksheet-active-cell')};
  const pivotPending=async()=>{
    assert.equal(await get(position,'value'),'');
    await gone(sel(options,'行字段 · '+station));
    await gone(dock);
  };
  const toggle=async(field,checked)=>{
    const before=await status();
    await tap(input(dock,field));await next(before,'toggle '+field);
    await until(async()=>await get(input(dock,field),'checked')===checked,'check state '+field);
  };
  const manage=async(name,expected)=>{
    const before=await state(),dialog='.sheet-source-manager[open]',list=sel(dialog,'连接与查询');
    await ribbon('数据管理');await wait(list);assert.equal(await get(list,'length'),expected);
    if(expected)assert.match(await get(list),/Station values/u);
    await preserve('manage-'+name,before);
    await click(dialog,'关闭');await gone(dialog);assert.deepEqual(await state(),before);
  };

  await resize(1920,1050);await openOffice(book,grid);await edit();
  await point('I19');await manage('empty',0);
  await obtain('从文件获取(F)…');await choose(source);await wait(input(importer,'第 3 列'));
  await change(input(importer,'标题行'),'2');await tap(input(importer,'全选列'));
  for(let i=1;i<=3;i++)await tap(input(importer,'第 '+i+' 列'));
  await pic('projection');await click(importer,'导入');await gone(importer);await wait(btn(editor,'选择列 · Stage'));
  assert.deepEqual(await gridRows(),preview);await output();await originalAt();await save('existing',sheets,1);
  await value('Readings','F23','Shift 4');await point('F23');await manage('book',1);await point('I19');
  await originalAt();await point('B3');await manage('selected',1);
  const baseline=await state();

  // Keep a nontrivial draft while cancelling both the warning and the output dialog.
  await openEditor();await click(editor,'选择列 · Stage');await click(editor,'筛选');
  await change(sel(action,'筛选条件'),'equals');await change(input(action,'筛选值'),'Morning');
  await click(action,'确定');await wait(btn(editor,'删除步骤 · 1'));
  const filtered=[preview[0],preview[2]];
  assert.deepEqual(await gridRows(),filtered);await pic('filter');
  await openOptions();await pic('target');await propose(type,'pivot');await pic('warning');
  await click(warning,'取消');await gone(warning);
  assert.equal(await get(type,'value'),'table');assert.equal(await get(position,'value'),original);
  await preserve('cancel-warning',baseline);
  await confirm(type,'pivot');await pivotPending();await click(options,'取消');await gone(options);
  assert.deepEqual(await gridRows(),filtered);await preserve('cancel-output',baseline);
  await openOptions();await propose(type,'connection');await click(warning,'关闭');await gone(warning);
  assert.equal(await get(type,'value'),'table');await click(options,'关闭');await gone(options);
  assert.deepEqual(await gridRows(),filtered);await click(editor,'关闭');await gone(editor);
  await originalAt();await preserve('close-editor',baseline);

  // A failed target must not release the original sheet or change its query.
  await openEditor();await openOptions();
  const id=name=>evaluate('Array.from('+ui(position)+'.options).find(o=>o.textContent==='+JSON.stringify(name)+')?.value');
  const same=await id(station),readings=await id('Readings');assert.ok(same&&readings);
  await confirm(position,same);await wait(start);await change(start,'C6');
  await click(options,'输出');await until(async()=>String(await get(options+' [role=status]')).includes('重叠'),'overlap warning');
  await preserve('overlap',baseline);
  await change(position,readings);await change(start,'A1');await click(options,'输出');
  await until(async()=>!!await get(options+' [role=status]'),'occupied destination warning');
  await preserve('occupied',baseline);
  await change(start,'M4');await apply('move table');await emptyAt();await region('Readings','MNO',4,rows);
  await history('undo-move-before-save');await originalAt();
  await history('redo-move-before-save',false);await emptyAt();await region('Readings','MNO',4,rows);
  await save('moved',sheets,1);
  await history('undo-move-selection');await emptyAt();await region('Readings','MNO',4,rows);
  await history('undo-move');await originalAt();await pic('undo-move');

  await openEditor();await openOptions();await confirm(type,'connection');
  assert.equal(await get(position,'disabled'),true);await pic('only');
  await apply('retain connection');await emptyAt();await save('connection',sheets,0);
  await history('undo-connection');await originalAt();await pic('undo-connection');

  await openEditor();await openOptions();await confirm(type,'pivot');
  await pivotPending();await pic('fields');
  await apply('convert to pivot');await wait(place);await wait(input(dock,'Stage'));
  assert.deepEqual(await evaluate('Array.from('+ui(dock)+'.querySelectorAll("input[type=checkbox]"),e=>[e.ariaLabel,e.checked])'),
    [['Flow',false],['Stage',false],['Valve',false]]);
  await save('blank',[pivot,...sheets],0);
  const blank=await state();
  await click(dock,'关闭字段列表');await gone(dock);await wait(place);await preserve('close-dock',blank);
  await point('H4');await point('A1');await wait(input(dock,'Stage'));await preserve('reopened-dock',blank);
  await toggle('Flow',true);await gone(place);
  await region(pivot,'A',1,[['求和项:Flow'],[465]]);await save('flowonly',[pivot,...sheets],0);
  await history('undo-flow');await wait(place);await wait(input(dock,'Stage'));await pic('undo-flow');
  await toggle('Stage',true);await gone(place);await region(pivot,'A',1,totals.map(r=>[r[0]]));
  await save('stageonly',[pivot,...sheets],0);
  await toggle('Flow',true);await resultAt();
  assert.equal(await get(sel(dock,'行字段'),'value'),'2');assert.equal(await get(sel(dock,'值字段'),'value'),'1');
  assert.equal(await get(sel(dock,'列字段'),'value'),'');assert.equal(await get(sel(dock,'值汇总方式'),'value'),'sum');
  const zip=await save('retarget',[pivot,...sheets],0);
  const linked=(parts,role)=>{
    const targets=parts.flatMap(path=>[...strFromU8(zip[path]).matchAll(/<Relationship\s[^>]+>/gu)]
      .filter(([tag])=>tag.includes('/'+role+'"'))
      .map(([tag])=>posix.join(posix.dirname(path),'..',tag.match(/\bTarget="([^"]+)"/u)[1])));
    assert.equal(targets.length,1,role);assert.ok(zip[targets[0]],role);
    return targets[0];
  };
  const part=linked(Object.keys(zip).filter(n=>n.startsWith('xl/worksheets/_rels/')),'pivotTable');
  assert.match(strFromU8(zip[part]),/<pivotTableDefinition\b[\s\S]*PivotStylePreset2_Accent1/u);
  const cache=linked([posix.join(posix.dirname(part),'_rels',posix.basename(part)+'.rels')],'pivotCacheDefinition');
  assert.match(strFromU8(zip[cache]),/<cacheSource type="external" connectionId="1"/u);
  await history('undo-values');await inspect('undo-values','stage');await region(pivot,'A',1,totals.map(r=>[r[0]]));await value(pivot,'B5','');await pic('undo-values');
  await history('undo-rows');await inspect('undo-rows','empty');await wait(place);await pic('undo-rows');
  await history('undo-pivot');await inspect('undo-pivot','table');await originalAt();await gone(dock);await pic('undo-pivot');
  await history('redo-empty',false);await inspect('redo-empty','empty');await emptyAt();await value(pivot,'A1','');await wait(place);await pic('redo-empty');
  await history('redo-stage',false);await inspect('redo-stage','stage');await value(pivot,'A5','总计');await pic('redo-stage');
  await history('redo-pivot',false);await inspect('redo-pivot','both');await emptyAt();await resultAt();await pic('redo-pivot');
  assert.equal((await status()).dirty,false);
  if(process.env.MOKREW_XLSX_QUERY_RESTORE==='1'){
    // A second traversal must restore the query itself, not a static copy
    // of its visible results or an orphaned pivot cache.
    for(const name of ['values','rows','pivot'])await history('restore-'+name);
    await inspect('restored','table');await originalAt();await gone(dock);
    await saveDocument();
    const data=bytes(book),parts=unzipSync(data);
    const entries=Object.keys(parts);
    assert.ok(!entries.some(n=>/^xl\/pivot(?:Cache|Tables)\//u.test(n)));
    assert.equal(entries.filter(n=>/^xl\/queryTables\/queryTable\d+\.xml$/u.test(n)).length,1);
    assert.equal(entries.filter(n=>/^xl\/tables\/table\d+\.xml$/u.test(n)).length,1);
    assert.equal((await state()).dirty,false);
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'restored.xlsx'),data);
    const expected=unzipSync(initialBytes);
    const hashes=z=>Object.fromEntries(Object.entries(z).map(([name,part])=>[name,sha(part)]));
    trace.restored={sha256:sha(data),original:hashes(expected),parts:hashes(parts)};
    // Undo must restore every part. Sheet ids already exposed to clients
    // stay reserved so a stale reference cannot identify a different sheet.
    const workbook='xl/workbook.xml';
    const reservation='<ext uri="urn:mokrew:xlsx:sheet-identity:1"><mkSheet:sheetIdentity xmlns:mkSheet="urn:mokrew:xlsx:sheet-identity:1" maximumId="4"/></ext>';
    const before=strFromU8(expected[workbook]),restored=strFromU8(parts[workbook]);
    assert.ok(!before.includes('sheet-identity:')&&before.includes('</extLst>'));
    assert.equal(restored,before.replace('</extLst>',reservation+'</extLst>'));
    assert.deepEqual(Object.keys(parts).sort(),Object.keys(expected).sort());
    for(const name of entries)if(name!==workbook)assert.equal(trace.restored.parts[name],trace.restored.original[name],name);
    trace.restored.onlyDifference=reservation;
    await pic('restored');
    await reopenSavedOffice(book,grid);await inspect('reopened','table');await originalAt();
    await edit();await point('B3');await manage('restored',1);await openEditor();
    await pic('restored-preview');await click(editor,'关闭');await gone(editor);
    assert.equal(sha(bytes(book)),trace.restored.sha256);
    assert.equal(sha(bytes(source)),trace.inputs['refresh330.xlsx']);
    console.log('Query history restored and reopened');
    return;
  }
  await reopenSavedOffice(book,grid);await emptyAt();await resultAt();await pic('reopen');
  assert.equal(sha(bytes(book)),trace.saves.retarget.sha256);assert.equal(sha(bytes(source)),trace.inputs['refresh330.xlsx']);
  console.log('Query retarget passed');
}
