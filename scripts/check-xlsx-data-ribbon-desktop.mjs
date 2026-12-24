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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';

const file='xlsx-04-tables-validation-review.xlsx';
const ordinary='adjacent-region-04.xlsx';
export const xlsxDataRibbonFixtures=[file,{source:file,name:ordinary}];
const grid='.worksheet-grid:not([hidden])';
const cell=ref=>grid+' td[data-cell="'+ref+'"]';
const arrow=ref=>cell(ref)+' button.worksheet-filter-button';
const bar='.worksheet-formula-editing > .worksheet-formula-input';
const ribbon='.document-ribbon:not([hidden]) ';
const button=label=>ribbon+'button[aria-label="'+label+'"]';
const item=label=>'[role^=menuitem][aria-label="'+label+'"]';
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');

export async function checkXlsxDataRibbon({project,tree,activeDocument,host,ui,evaluate,call,until,openOffice,
  resize,toggleMax,gridValue,mouseClick,pressEnter,valueOf,shot,saveDocument,savedChecklistSamples}) {
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
  let activeFile=file;
  const bytes=()=>readFileSync(join(project,activeFile));
  const record={file,original:hash(bytes()),actions:[],menus:[],saves:[]};
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const visible=s=>evaluate('Boolean('+ui(s)+'?.getClientRects().length)');
  const wait=s=>until(()=>visible(s),s);
  const frames=()=>evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  const tap=async s=>{await wait(s);await mouseClick(s)};
  const press=async(key,code,windowsVirtualKeyCode,modifiers=0)=>{
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{key,code,windowsVirtualKeyCode,type,modifiers});
  };
  const toggle=()=>press('L','KeyL',76,8|(process.platform==='darwin'?4:2));
  const change=async(label,invoke,delta=1)=>{
    const before=await status();
    await invoke();
    const next=await until(async()=>{const state=await status();return state.revision!==before.revision&&state},label);
    assert.equal(next.cursor-before.cursor,delta,label);
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision==='+JSON.stringify(String(next.revision))),'paint '+label);
    await frames();
    const focus=await evaluate(ui(grid+' td.worksheet-active-cell')+'?.dataset.cell');
    record.actions.push({label,cursor:next.cursor,focus});
    console.log(label,focus);
  };
  const undo=()=>change('撤销',()=>tap('.office-quick-actions button[aria-label="撤销"]:not(:disabled)'),-1);
  const state=async(active,enabled)=>{
    await wait(button('自动筛选')+'[aria-pressed="'+active+'"]');
    for(const name of ['全部显示','重新应用'])await wait(button(name)+(enabled?':not(:disabled)':':disabled'));
  };
  const choose=async ref=>{await tap(cell(ref));await wait(cell(ref)+'.worksheet-active-cell');await frames()};
  const menu=async(name,expected)=>{
    await tap(button(name));
    await wait(item(expected[0]));
    const labels=await evaluate('[...document.querySelectorAll("[role^=menuitem]")].filter(b=>b.getClientRects().length).map(b=>b.getAttribute("aria-label"))');
    assert.deepEqual(labels,expected);
    if(name==='筛选选项')assert.match(await evaluate(ui(item('筛选'))+'.textContent'),/⇧⌘L/u);
    await evaluate('Promise.all([...document.querySelectorAll(".popup-enter")].flatMap(el=>el.getAnimations()).map(a=>a.finished.catch(()=>{})))');
    record.menus.push({name,labels});
  };
  const summary=n=>wait('.worksheet-filter-summary:not([hidden])[data-visible="'+n+'"][data-total="18"]');
  const save=async(label,hidden,ordinary)=>{
    await saveDocument();
    const data=bytes(),doc=open(file,data,{preview:false});
    try{
      const s=[...doc.ast().worksheets.values()][0];
      assert.deepEqual(s.rows.filter(r=>r.hidden).map(r=>r.index),hidden);
      assert.equal(s.tables[0].filter.reference,'A3:F21');
      assert.equal(s.autoFilter?.reference,ordinary);
      record.saves.push({label,sha256:hash(data),hidden,ordinary,table:s.tables[0].filter});
      if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,label+'.xlsx'),data);
    }finally{doc.close()}
  };
  // Recreate the ordinary block left by the guest's advanced copy next
  // to ReviewRecords. Prepare only the cells. All filter changes use the UI.
  const base=open(file,bytes(),{preview:false});
  try{
    const sheet=[...base.ast().worksheets.values()][0].id;
    const read=cell=>base.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:sheet,cell}}).xlsx.cell.value;
    const values=[3,9,16,17,18,19,20,21].map(row=>[...'ABCDEF'].map(col=>read(col+row)));
    values[1][2]=26;
    base.apply({kind:'sheet.setRange',sheet,startCell:'J4',values});
    const copy=base.serialize();
    record.adjacent=hash(copy);
    writeFileSync(join(project,ordinary),copy);
  }finally{base.close()}
  await resize(1700,970);
  await openOffice(file,grid);
  if(!await visible(bar))await tap('.document-mode[aria-label="编辑"]');
  await wait(bar);
  await choose('C5');
  await tap(ribbon+'[data-office-tab="data"]');
  await wait(button('筛选选项'));
  await frames();
  await shot('data-initial');
  const tools=['数据透视表','自动筛选','全部显示','重新应用','排序','重复项','分列','有效性'];
  record.tools=await evaluate('['+tools.map(label=>ui(button(label))).join(',')+'].map(el=>{const r=el.getBoundingClientRect();return [el.getAttribute("aria-label"),r.x,r.y,r.width,r.height]})');
  const x=i=>record.tools[i][1];
  assert.ok(record.tools.every(([,x,y,w,h])=>x>=0&&y>=0&&w>0&&h>0),JSON.stringify(record.tools));
  assert.ok(x(0)<x(1)&&x(1)<x(2)&&x(2)===x(3)&&record.tools[2][2]<record.tools[3][2]&&x(3)<x(4)&&x(4)<x(5)&&x(5)<=x(6)&&x(6)<=x(7));
  await state(false,false);
  const filter=()=>menu('筛选选项',['筛选','高级筛选']);
  await filter();
  await shot('data-toggle');
  const before=await status();
  await press('Escape','Escape',27);
  await until(async()=>!await visible(item('筛选')),'dismiss the menu');
  assert.equal((await status()).revision,before.revision);
  await filter();
  await change('从筛选菜单打开表格筛选',()=>tap(item('筛选')));
  await state(true,false);
  await wait(arrow('C3'));
  await choose('C5');
  await change('快捷键关闭表格筛选',toggle);
  await state(false,false);
  assert.ok(!await visible(arrow('C3')));
  await change('主按钮打开表格筛选',()=>tap(button('自动筛选')));
  await state(true,false);
  const panel='.worksheet-filter-values ',custom='.worksheet-filter-dialog ';
  await tap(arrow('C3'));
  await tap(panel+'button[aria-label="数字筛选"]');
  await tap(item('介于'));
  await wait(custom+'[aria-label="第一个值"]');
  await valueOf(custom+'[aria-label="第一个值"]','19.4');
  await valueOf(custom+'[aria-label="第二个值"]','24.2');
  await change('Reading 闭区间',()=>tap(custom+'button[type=submit]'));
  await summary(9);
  await state(true,true);
  await filter();
  await shot('data-active');
  await press('Escape','Escape',27);
  await choose('C9');
  await change('C9 改为 26',()=>pressEnter(bar,'26'));
  await summary(9);
  await shot('data-edited');
  await change('重新应用',()=>tap(button('重新应用')));
  await summary(8);
  assert.ok(!await visible(cell('C9')));
  await shot('data-reapplied');
  await save('table-reapplied',[4,5,6,7,9,17,18,19,20,21]);
  await change('全部显示',()=>tap(button('全部显示')));
  await state(true,false);
  await summary(18);
  await gridValue('Review','C9','26');
  await shot('data-restored');
  await undo();
  await summary(8);
  await undo();
  await summary(9);
  await undo();
  await gridValue('Review','C9','20');
  await undo();
  await state(true,false);
  await choose('C5');
  for(const [order,value,id] of [['降序','27.2','RV-18'],['升序','17','RV-1']]){
    await menu('排序选项',['升序','降序','自定义排序']);
    await shot('data-sort-menu-'+id);
    await change(order,()=>tap(item(order)));
    await gridValue('Review','C4',value);
    await gridValue('Review','A4',id);
    await gridValue('Review','C3','Reading');
    await shot('data-sort-'+id);
  }
  await undo();
  await gridValue('Review','C4','27.2');
  await undo();
  await gridValue('Review','C4','17');
  await toggleMax(false);
  activeFile=ordinary;
  await openOffice(ordinary,grid);
  if(!await visible(bar))await tap('.document-mode[aria-label="编辑"]');
  await wait(bar);
  await tap(ribbon+'[data-office-tab="data"]');
  await choose('L7');
  await state(false,false);
  await change('邻接普通区域主按钮',()=>tap(button('自动筛选')));
  await wait(arrow('L4'));
  assert.ok(!await visible(arrow('C3')));
  await choose('L7');
  await change('快捷键关闭普通区域',toggle);
  assert.ok(!await visible(arrow('L4')));
  await choose('L7');
  await change('快捷键开启普通区域',toggle);
  await wait(arrow('L4'));
  await choose('C5');
  await change('快捷键开启表格且保留普通区域',toggle);
  await wait(arrow('C3'));
  await wait(arrow('L4'));
  assert.ok(!await visible(arrow('L3')));
  assert.ok(!await visible(arrow('C4')));
  await summary(18);
  await shot('data-two-ranges');
  await save('table-and-ordinary',[],'J4:O11');
  await change('主按钮关闭表格且保留普通区域',()=>tap(button('自动筛选')));
  assert.ok(!await visible(arrow('C3')));
  await wait(arrow('L4'));
  await undo();
  await wait(arrow('C3'));
  await wait(arrow('L4'));
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'data-ribbon.json'),JSON.stringify(record,null,2)+'\n');
  await resize(1280,900);
}
