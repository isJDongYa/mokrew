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
// End-to-end sampling only, no latency thresholds. All lanes use separate files of identical origin.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {join} from 'node:path';
import {arch,cpus,platform,release,totalmem} from 'node:os';
import {createRequire} from 'node:module';
import {pathToFileURL} from 'node:url';
import {readFileSync as read,writeFileSync as write,copyFileSync as copy} from 'node:fs';
const name='arch07-table-05abd2abc358.xlsx';
export const handoffFixtures=[name];
const grid='.worksheet-grid:not([hidden])';
const sheetId='workbook:sheet:1';
const command={kind:'sheet.setCell',sheet:sheetId,cell:'C6',value:19};
const cell='D6',selector={scope:'cell',cell,sheetId};
const initial=24,changed=38;
const hash=b=>createHash('sha256').update(b).digest('hex');

export async function checkHandoff({project,tree,host,openOffice,activeDocument,until,hit,pressEnter,shot,saveDocument,
  gridValue,resize,reopenSavedOffice,savedChecklistSamples,evaluate}){
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
  const path=join(project,name),original=hash(read(path)),build=read(join(tree,'tree-lock.sha256'),'utf8').trim();
  const agentPath=join(project,'handoff-agent.xlsx'),enginePath=join(project,'handoff-engine.xlsx');
  copy(path,agentPath);copy(path,enginePath);
  const lanes=[];
  let reference;
  const cpu=cpus();
  const environment={platform:platform(),osRelease:release(),arch:arch(),processor:cpu[0]?.model,
    cores:cpu.length,memoryBytes:totalmem(),node:process.version,electron:createRequire(import.meta.url)('electron/package.json').version};
  const timing={samples:1,unit:'ms',clock:'performance.now',read:'Data!D6',write:'Data!C6',
    engine:'read and open, AST query, edit, compile and flush',
    ui:'file tree to mounted grid, visible cell, input through dependent repaint, save through clean tab',
    agent:'document_open, document_read, document_edit, document_save'};
  const timer=lane=>{
    const ms={};lanes.push({lane,ms});
    return async(key,f)=>{
      const t=performance.now();const result=await f();ms[key]=performance.now()-t;
      return result;
    };
  };
  const output=savedChecklistSamples??project;
  const view=s=>s.readWorkbookView({view:'xlsx-agent-ast',selector}).xlsx.cell;
  function verify(file){
    const result=read(file),digest=hash(result);
    assert.notEqual(original,digest);
    const s=open(name,result,{preview:false,calculateOnOpen:false});
    try{
      const {formulaForms,value,valueKind}=view(s);
      assert.equal(value,changed);assert.equal(valueKind,'number');assert.equal(formulaForms.effective,'Orders[[#This Row],[Count]]*2');
      assert.equal(s.readWorkbookView({view:'xlsx-agent-ast',selector:{...selector,cell:'C6'}}).xlsx.cell.value,19);
      assert.equal(s.readWorkbookView({view:'xlsx-agent-ast',selector:{...selector,cell:'D8'}}).xlsx.cell.value,70);
      assert.equal(s.readWorkbookView({view:'xlsx-agent-ast',selector:{...selector,cell:'H1'}}).xlsx.cell.value,35);
      const sheet=s.ast().worksheets.get(sheetId);
      const semantic={
        tables:sheet.tables.map(t=>({name:t.name,range:t.range,columns:t.columns.map(c=>({id:c.id,name:c.name}))})),
        cells:sheet.cells.map(({reference:cell})=>{
          const value=s.readWorkbookView({view:'xlsx-agent-ast',selector:{...selector,cell}}).xlsx.cell;
          return {cell,type:value.valueKind,value:value.value,formula:value.formulaForms?.effective,style:value.styleIndex};
        }),
      };
      assert.equal(semantic.tables[0].range,'B5:D8');
      assert.deepEqual(semantic.tables[0].columns.map(c=>c.name),['Category','Count','Double']);
      assert.equal(semantic.cells.find(v=>v.cell==='A1').value,417);
      reference??=semantic;
      assert.deepEqual(semantic,reference);
      assert.ok(s.apply({...command,value:20}).changed);assert.equal(view(s).value,40);
      assert.ok(s.undo());assert.equal(view(s).value,changed);
      const lane=lanes.at(-1);
      lane.file='saved-'+lane.lane+'.xlsx';
      write(join(output,lane.file),result);
      lane.digest=digest;lane.semantic=hash(JSON.stringify(semantic));lane.formula=formulaForms.effective;lane.value=value;lane.type=valueKind;
      assert.deepEqual(Object.keys(lane.ms),['open','read','edit','save']);
      assert.ok(Object.values(lane.ms).every(t=>Number.isFinite(t)&&t>0));
      console.log(JSON.stringify(lane));
      write(join(output,'handoff.json'),JSON.stringify({name,original,build,command,lanes,reference,timing,environment},null,2));
    }finally{s.close()}
  }
  const engine=timer('engine');
  const s=await engine('open',()=>open(name,read(enginePath),{preview:false}));
  try{
    assert.equal((await engine('read',()=>view(s))).value,initial);
    const root=s.ast();
    assert.ok((await engine('edit',()=>s.apply(command))).changed);
    assert.notEqual(s.ast(),root);assert.equal(view(s).value,changed);
    assert.ok(s.undo());assert.equal(view(s).value,initial);assert.ok(s.redo());assert.equal(view(s).value,changed);
    assert.equal(hash(read(enginePath)),original);
    await engine('save',()=>write(enginePath,s.serialize(),{flush:true}));
  }finally{s.close()}
  verify(enginePath);
  await resize(1480,940);
  const ui=timer('ui');
  await ui('open',()=>openOffice(name,grid));
  const id=await activeDocument(),status=()=>host.runtime.dispatch('document.status',{id});
  await ui('read',()=>gridValue('Data',cell,String(initial)));
  const visible=async()=>{
    const display=async()=>evaluate(`(()=>{
      const cell=document.querySelector('.worksheet-grid:not([hidden]) td[data-cell="D6"]');
      if(!cell)return;
      const style=getComputedStyle(cell),rect=cell.getBoundingClientRect();
      return {text:cell.textContent,color:style.color,top:rect.top,bottom:rect.bottom,height:innerHeight,
        visible:cell.checkVisibility({checkOpacity:true,checkVisibilityCSS:true})};
    })()`);
    const state=await display();
    console.log('Checking Data!D6 display',JSON.stringify(state));
    await until(async()=>{
      const current=await display();
      return current?.visible&&current.top>=0&&current.bottom<current.height&&
        (!current.color.startsWith('rgba(')||Number.parseFloat(current.color.split(',').at(-1))>0);
    },'Data!D6 is on-screen with a visible font');
  };
  await visible();
  await shot('handoff-original');
  await hit('edit the open workbook','button.document-mode[aria-label="编辑"]');
  await until(async()=>(await status()).mode==='edit','ready to edit');
  const start=await status();
  await pressEnter('.worksheet-formula > input:first-child','C6');
  await ui('edit',async()=>{
    await pressEnter('.worksheet-formula-input','19');
    await gridValue('Data',cell,String(changed));
    await until(async()=>(await status()).dirty,'the formula update reached the live workbook');
  });
  assert.equal((await status()).revision,start.revision+1);
  for(const [label,expected] of [['撤销',initial],['重做',changed]]){
    await hit(label,'.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)');
    await gridValue('Data',cell,String(expected));
  }
  assert.equal(hash(read(path)),original);
  await ui('save',()=>saveDocument());
  assert.equal((await status()).dirty,false);
  await reopenSavedOffice(name,grid);
  await gridValue('Data',cell,String(changed));
  await gridValue('Data','D8','70');
  await visible();
  await shot('handoff-reopened');
  verify(path);
  const workspace=host.runtime.snapshot().workspaces.find(w=>w.path===project)?.id;
  assert.ok(workspace);
  const invoke=async(name,input)=>{
    let result=await host.runtime.dispatch('tool.invoke',{workspace,name,input});
    if(result.detailResource)result=JSON.parse(host.runtime.resources.bytes(result.detailResource).toString('utf8'));
    assert.equal(result.ok,true,result.text);
    return result.value??JSON.parse(result.text);
  };
  assert.equal(hash(read(agentPath)),original);
  const agent=timer('agent');
  const {id:agentId}=await agent('open',()=>invoke('document_open',{path:agentPath}));
  assert.ok(agentId&&agentId!==id);
  const query=()=>invoke('document_read',{id:agentId,xlsx:selector});
  const result=await agent('read',query);
  assert.equal(result.content.xlsx.cell.value,initial);
  const revision=result.document.revision;
  const receipt=await agent('edit',()=>invoke('document_edit',{id:agentId,revision,command}));
  assert.equal(receipt.revision,revision+1);
  let current=await query();
  assert.equal(current.content.xlsx.cell.value,changed);
  for(const [direction,expected] of [['undo',initial],['redo',changed]]){
    await invoke('document_edit',{id:agentId,revision:current.document.revision,direction});
    current=await query();
    assert.equal(current.content.xlsx.cell.value,expected);
  }
  assert.equal(hash(read(agentPath)),original);
  await agent('save',()=>invoke('document_save',{id:agentId,revision:current.document.revision}));
  await host.runtime.dispatch('document.discard',{id:agentId});
  const saved=await invoke('document_read',{path:agentPath,xlsx:selector});
  assert.equal(saved.content.xlsx.cell.value,changed);
  assert.notEqual(saved.document?.id,agentId);
  verify(agentPath);
}
