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
// MOKREW_XLSX_SCENARIO_ONLY=1 MOKREW_XLSX_SCENARIO=tableEdit node scripts/check-desktop.mjs
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync,copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createHash} from 'node:crypto';
import { sheetOutlineColor } from './xlsx-edit-mode.mjs';

const review='xlsx-04-tables-validation-review.xlsx', pair='xlsx-01-operations-workbook.xlsx';
export const tableEditFixtures=[review,pair];
const grid='.worksheet-grid:not([hidden])',names='.worksheet-formula-editing > input:first-child';
const cell=address=>grid+' td[data-cell="'+address+'"]';
const tab='.document-ribbon [data-office-tab="table"]',name='.sheet-table-name-control input';
const resizeBox='.sheet-table-resize-dialog',entry=resizeBox+' .sheet-table-range input';
const alert='.sheet-table-message[role="alertdialog"]',picker='.sheet-setup-picker';
const handle='.worksheet-table-resize:not([hidden])';
const command=label=>'.document-ribbon button[aria-label="'+label+'"]:not(:disabled)';
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');

export async function checkTableEdit({host,activeDocument,resize,openOffice,reopenSavedOffice,toggleMax,saveDocument,project,tree,
  evaluate,until,ui,hit,pressEnter,mouseClick,mousePoint,shot,call,passed,savedChecklistSamples}){
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
  const input=readFileSync(join(project,review));
  const add=open(review,input,{preview:false});
  const sheet=add.ast().workbook.sheets[0].id;
  // The second disposable file contains a collision and visible table filters.
  add.apply({kind:'sheet.setRange',sheet,startCell:'H3',values:[['Other','Test'],['A',1],['B',2]]});
  add.apply({kind:'sheet.manageStructuredTable',action:'create',sheetId:sheet,name:'OtherTable',header:true,range:'H3:I5'});
  const details=add.serialize();
  add.close();
  const filtered=open(pair,details,{preview:false});
  filtered.apply({kind:'sheet.updateTable',sheetId:sheet,tableId:filtered.ast().worksheets.get(sheet).tables[0].id,autoFilter:true});
  writeFileSync(join(project,pair),filtered.serialize());
  filtered.close();
  const trace=[];
  const wait=selector=>until(()=>evaluate('Boolean('+ui(selector)+'?.getClientRects().length)'),selector);
  const gone=selector=>until(()=>evaluate('!'+ui(selector)),'closed '+selector);
  const frames=()=>evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(1))))');
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const tables=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'}))
    .content.workbook.sheets.find(s=>s.name==='Review').tables.map(t=>({name:t.name,range:t.range}));
  const click=async selector=>{await wait(selector);await mouseClick(selector);await frames()};
  const read=selector=>evaluate(ui(selector)+'?.value');
  const capture=async(label,fields={})=>{
    await frames();
    const {revision,cursor,dirty}=await status();
    const record={label,revision,cursor,dirty,tables:await tables(),...fields};
    trace.push(record);
    console.log('tableEdit',JSON.stringify(record));
    await shot('table-edit-'+label);
  };
  const key=async(key,windowsVirtualKeyCode,modifiers=0)=>{
    for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode,modifiers});
    await frames();
  };
  const esc=()=>key('Escape',27),enter=()=>key('Enter',13);
  const fill=async(selector,value)=>{
    await evaluate(ui(selector)+'.select()');
    await call('Input.insertText',{text:value});
    await until(async()=>await read(selector)===value,'enter '+value);
  };
  const changed=async(work,delta=1)=>{
    const before=await status();
    await work();
    const after=await until(async()=>{const s=await status();return s.revision>before.revision && s},'new document revision');
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision==='+JSON.stringify(String(after.revision))),'displayed revision');
    assert.equal(after.cursor,before.cursor+delta);
    await frames();
  };
  const same=async before=>{
    const after=await status();
    for(const key of ['dirty','revision','cursor'])assert.equal(after[key],before[key],key);
  };
  const history=redo=>changed(()=>click('.office-quick-actions button[aria-label="'+(redo?'重做':'撤销')+'"]:not(:disabled)'),redo?1:-1);
  const edit=async()=>{
    if(!await evaluate('Boolean('+ui(names)+')'))await hit('edit review','.document-mode[aria-label="编辑"]');
    await wait(names);
    await pressEnter(names,'C5');
    await wait(cell('C5')+'.worksheet-active-cell');
    await tools();
  };
  const tools=async()=>{
    if(!await evaluate(ui(tab)+'?.getAttribute("aria-selected")==="true"'))await click(tab);
    await wait(name);
  };
  const checkpoint=async(file,label)=>{
    await saveDocument();
    const path=join(project,file);
    const bytes=readFileSync(path);
    if(savedChecklistSamples)copyFileSync(path,join(savedChecklistSamples,label+'.xlsx'));
    const opened=open(file,bytes,{preview:false});
    const result=opened.ast().worksheets.get(sheet).tables.map(t=>({name:t.name,range:t.range}));
    opened.close();
    assert.deepEqual(result,await tables());
    await reopenSavedOffice(file,grid);
    await until(async()=>JSON.stringify(await tables())===JSON.stringify(result),'native tables survived reopen');
    await capture(label+'-reopen',{sha256:sha(bytes)});
    await edit();
  };
  const drag=async(start,end,lowerEdge=false)=>{
    const a=await mousePoint(start),b=await mousePoint(end);
    if(lowerEdge)a.y=await evaluate('Math.floor('+ui(start)+'.getBoundingClientRect().bottom)-2');
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...a});
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...a,button:'left',buttons:1,clickCount:1});
    for(const t of [.2,.5,.8,1])await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:a.x+t*(b.x-a.x),y:a.y+t*(b.y-a.y),button:'left',buttons:1});
    await frames();
    return ()=>call('Input.dispatchMouseEvent',{type:'mouseReleased',...b,button:'left',clickCount:1});
  };
  await resize(1840,982);
  await openOffice(review,grid);
  await edit();
  const original=await status();
  assert.equal(await read(name),'ReviewRecords');
  await click(name);
  const selected=await evaluate('['+ui(name)+'.selectionStart,'+ui(name)+'.selectionEnd]');
  assert.deepEqual(selected,[0,'ReviewRecords'.length]);
  await capture('name',{selected});
  await fill(name,'EscapeTest');
  await changed(esc);
  await tools();
  assert.equal(await read(name),'EscapeTest');
  await capture('escaped');
  await history(false);
  await tools();
  assert.equal(await read(name),'ReviewRecords');
  const afterEscape=await status();
  assert.equal(afterEscape.cursor,original.cursor);
  for(const value of ['Bad-Name','C5']){
    await fill(name,value);
    await enter();
    await wait(alert);
    await capture(value==='C5'?'address':'invalid',{value});
    await click(alert+' .primary-button');
    await same(afterEscape);
  }
  await fill(name,'ReviewData');
  await changed(enter);
  await tools();
  assert.equal(await read(name),'ReviewData');
  await capture('renamed');
  await history(false);
  await tools();
  assert.equal(await read(name),'ReviewRecords');

  await click(command('调整表格大小'));
  await wait(entry);
  assert.equal(await read(entry),'=$A$3:$F$21');
  await capture('resize',{address:await read(entry)});
  const start=await status();
  for(const [label,area] of [['shifted','A4:F22'],['disjoint','J3:L22'],['short','A3:F3']]){
    await fill(entry,area);
    await click(resizeBox+' button[type=submit]');
    await wait(alert);
    assert.match(await evaluate(ui(alert)+'.textContent'),/同一行.*重叠.*一行数据/u);
    await capture(label,{area});
    await click(alert+' .primary-button');
    await same(start);
  }
  await esc();
  await gone(resizeBox);
  await same(start);
  await tools();
  await click(command('调整表格大小'));
  await click(resizeBox+' [aria-label="从工作表选择"]');
  await wait(picker+' input');
  const release=await drag(cell('A3'),cell('F22'));
  await release();
  await until(async()=>await read(picker+' input')==='=$A$3:$F$22','picked exact grid range');
  await capture('pick',{address:await read(picker+' input')});
  await click(picker+' [aria-label="确定"]');
  await wait(entry);
  assert.equal(await read(entry),'=$A$3:$F$22');
  await changed(()=>click(resizeBox+' button[type=submit]'));
  assert.deepEqual(await tables(),[{name:'ReviewRecords',range:'A3:F22'}]);
  await capture('extended');
  await checkpoint(review,'extended');
  const beforeEdge=await status();
  const releaseEdge=await drag(cell('F22'),cell('F24'),true);
  await releaseEdge();
  await frames();
  const cells=await evaluate('Array.from(document.querySelectorAll('+JSON.stringify(grid+' td[aria-selected=true]')+'),n=>n.dataset.cell)');
  assert.deepEqual(cells,['F22','F23','F24']);
  await same(beforeEdge);
  await capture('edge',{cells});
  await edit();
  await click(command('调整表格大小'));
  await fill(entry,'B3:F22');
  await changed(enter);
  assert.deepEqual(await tables(),[{name:'ReviewRecords',range:'B3:F22'}]);
  await capture('left');
  await history(false);
  assert.deepEqual(await tables(),[{name:'ReviewRecords',range:'A3:F22'}]);
  await tools();
  await click(command('调整表格大小'));
  await fill(entry,'A3:F21');
  await changed(enter);
  await wait(handle);
  const beforeDrag=await status();
  const corner=await evaluate(`(()=>{
    const a=${ui(handle)},b=${ui(cell('F21'))},r=a.getBoundingClientRect(),c=b.getBoundingClientRect();
    return {cursor:getComputedStyle(a).cursor,color:getComputedStyle(a,'::before').backgroundColor,dx:r.right-c.right,dy:r.bottom-c.bottom};
  })()`);
  assert.ok(Math.abs(corner.dx)<=1&&Math.abs(corner.dy)<=1);
  assert.equal(corner.cursor,'nwse-resize');
  assert.equal(corner.color,'rgb(56, 124, 206)');
  const drop=await drag(handle,cell('F23'));
  const edge=cell('F23')+' .worksheet-table-boundary[data-preview]';
  await wait(edge);
  const appearance=await evaluate(`((s)=>[s.borderRightStyle,s.borderBottomColor])(getComputedStyle(${ui(edge)}))`);
  assert.deepEqual(appearance,['solid',await sheetOutlineColor(evaluate)]);
  await capture('drag',{corner,appearance});
  await evaluate('window.dispatchEvent(new Event("blur"))');
  await drop();
  await same(beforeDrag);
  await wait(handle);
  assert.equal((await tables())[0].range,'A3:F21');
  const accept=await drag(handle,cell('F23'));
  await esc();
  await wait(edge);
  await capture('drag-escape');
  await changed(accept);
  assert.equal((await tables())[0].range,'A3:F23');
  await capture('released');
  await history(false);
  assert.equal((await tables())[0].range,'A3:F21');
  await capture('undo');
  await history(true);
  await checkpoint(review,'dragged');
  await toggleMax(false);
  await openOffice(pair,grid);
  await edit();
  await wait(cell('D3')+' [data-table-filter]');
  const initialPair=await status();
  await fill(name,'othertable');
  await enter();
  await wait(alert);
  assert.match(await evaluate(ui(alert)+'.textContent'),/已存在/u);
  await capture('duplicate');
  await click(alert+' .primary-button');
  await same(initialPair);
  await fill(name,'ReviewData');
  await changed(enter);
  await checkpoint(pair,'renamed');
  assert.equal(await read(name),'ReviewData');
  const initialConvert=await status();
  const styles=()=>evaluate(`['A3','C3','A4','A5','C16','F21','H3'].map(address=>{
    const n=document.querySelector('.worksheet-grid td[data-cell="'+address+'"]'),s=getComputedStyle(n);
    return [address,n.textContent.trim(),s.backgroundColor,s.color,s.fontWeight,s.borderBottomColor,s.borderBottomStyle];
  })`);
  const before=await styles();
  await click(command('转换为区域'));
  await wait(alert);
  assert.match(await evaluate(ui(alert)+'.textContent'),/是否将表转换为普通区域/u);
  await capture('confirm',{styles:before});
  await click(alert+' button[aria-label="取消"]');
  await same(initialConvert);
  await wait(cell('D3')+' [data-table-filter]');
  await capture('cancelled');
  await click(command('转换为区域'));
  await changed(()=>click(alert+' .primary-button'));
  await gone(tab);
  await gone(cell('D3')+' [data-table-filter]');
  await wait(cell('H3')+' [data-table-filter]');
  assert.deepEqual(await tables(),[{name:'OtherTable',range:'H3:I5'}]);
  const ordinary=await styles();
  await capture('converted',{styles:ordinary});
  await history(false);
  await wait(tab);
  await wait(cell('D3')+' [data-table-filter]');
  assert.deepEqual(await styles(),before);
  await capture('restored');
  await history(true);
  await gone(tab);
  await saveDocument();
  if(savedChecklistSamples)copyFileSync(join(project,pair),join(savedChecklistSamples,'converted.xlsx'));
  await reopenSavedOffice(pair,grid);
  await gone(cell('D3')+' [data-table-filter]');
  await wait(cell('H3')+' [data-table-filter]');
  assert.deepEqual(await tables(),[{name:'OtherTable',range:'H3:I5'}]);
  await capture('converted-reopen',{styles:await styles()});
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'table-edit.json'),JSON.stringify(trace,null,2)+'\n');
  assert.deepEqual(ordinary,before);
  assert.deepEqual(await styles(),before);
  passed('U-K02','U-K03','U-K04','U-K05','U-K13');
}
