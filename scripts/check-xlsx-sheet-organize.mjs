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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
const { createEmptyXlsxDocumentSession: blank,createXlsxDocumentSession: open } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const { blankCandidates,directoryPlan,renamePlan,renamePreview,sortPlan,sheetOrganizeTools } = await installed('growth.document.xlsx/dist/ui/sheet-organize-tools.js');

const zh=label=>label;
const id=n=>'workbook:sheet:'+n;
const read=(s,args={})=>s.readWorkbookView({view:'sheet-organization',...args});
const sheet=(s,n)=>s.ast().worksheets.get(id(n));
const cell=(s,n,address)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:id(n),cell:address}}).xlsx.cell;
const set=(n,cell,value)=>({kind:'sheet.setCell',sheet:id(n),cell,value});
const formula=(n,cell,text)=>({...set(n,cell,null),formula:{kind:'normal',text}});
const batch=(s,commands)=>s.apply({kind:'document.batch',commands});
const names=s=>read(s).sheets.map(s=>s.name);
const options={preview:false};
function workbook(first,...other){
  const s=blank('sheets.xlsx',options);
  if(first!=='Sheet1')s.apply({kind:'workbook.renameSheet',sheetId:id(1),name:first});
  for(const name of other)s.apply({kind:'workbook.addSheet',name});
  return s;
}
function verify(s,callback){
  callback(s);
  for(const mode of ['incremental','full']){
    const report=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(report.report.unplanned,[]);
    const other=open('roundtrip.xlsx',report.bytes,options);
    try {callback(other)} finally {other.close()}
  }
}

test('V068–070 menu, tab order, stable active sheet, cross-sheet formula, prefix, linked index, undo',()=>{
  const menu=sheetOrganizeTools({label:([zh])=>zh});
  assert.deepEqual(menu.map(x=>x.label),['创建表格目录','工作表排序','批量改名','删除空白表']);
  const s=workbook('Cases','Zinc','Alpha');
  batch(s,[set(3,'B2',12),formula(1,'C2','Alpha!B2*2')]);
  const {sheets}=read(s);
  const order=[sheets[2],sheets[0],sheets[1]];
  assert.deepEqual(sortPlan(sheets,sheets),[]);
  assert.deepEqual(names(s),['Cases','Zinc','Alpha']);
  batch(s,sortPlan(sheets,order));
  verify(s,book=>{
    assert.deepEqual(names(book),['Alpha','Cases','Zinc']);
    assert.equal(book.ast().workbook.views[0].activeSheet,1);
    assert.equal(cell(book,1,'C2').value,24);
  });
  const renamed=renamePreview(order,{mode:'add',to:'QA'});
  batch(s,renamePlan(order,renamed,zh));
  const settings={destination:'',name:'Sheet1',start:'A1',back:''};
  batch(s,directoryPlan(read(s),settings,zh));
  verify(s,book=>{
    assert.deepEqual(names(book),['QAAlpha','QACases','QAZinc','Sheet1']);
    assert.equal(cell(book,1,'C2').value,24);
    assert.match(sheet(book,1).cells[0].formula.text,/QAAlpha/u);
    assert.equal(cell(book,4,'A1').value,'工作表目录');
    assert.deepEqual([2,3,4].map(i=>cell(book,4,'A'+i).value),renamed);
    assert.deepEqual(sheet(book,4).hyperlinks.map(h=>[h.kind,h.reference,h.location]),
      renamed.map((n,i)=>['internal','A'+(i+2),"'"+n+"'!A1"]));
    assert.equal(sheet(book,2).hyperlinks.length,0);
  });
  s.undo();assert.deepEqual(names(s),renamed);
  s.undo();assert.deepEqual(names(s),['Alpha','Cases','Zinc']);
  s.undo();assert.deepEqual(names(s),['Cases','Zinc','Alpha']);s.close();
});

test('V068 existing target, apostrophes, output and return conflicts, links, one-step undo, stale snapshot',()=>{
  const s=workbook('目录',"O'Brien",'Data');
  let config={destination:id(1),start:'$C$5',back:'$A$1'};
  batch(s,[set(1,'C7',1),set(2,'A1','keep'),formula(3,'A1','""')]);
  const before=read(s,config);
  assert.throws(()=>directoryPlan(before,config,zh),/目录!C7.*O'Brien!A1.*Data!A1/u);
  assert.equal(cell(s,2,'A1').value,'keep');
  config={...config,start:'D8',back:'B2'};
  batch(s,directoryPlan(read(s,config),config,zh));
  assert.throws(()=>read(s,{expected:before.expected}),{code:'XLSX_STALE_REVISION'});
  verify(s,book=>{
    assert.equal(cell(book,1,'D9').value,"O'Brien");
    assert.deepEqual(sheet(book,1).hyperlinks.map(h=>h.location),["'O''Brien'!A1","'Data'!A1"]);
    assert.equal(cell(book,2,'B2').value,'返回目录');
    assert.equal(sheet(book,2).hyperlinks[0].location,"'目录'!D9");
    assert.equal(sheet(book,3).hyperlinks[0].location,"'目录'!D10");
    assert.equal(cell(book,2,'A1').value,'keep');
  });
  s.undo();assert.equal(sheet(s,1).hyperlinks.length,0);assert.equal(sheet(s,2).hyperlinks.length,0);s.close();
});

test('V068 new directory reserves deleted and undone identities, including return links',()=>{
  const s=workbook('Budget','Copy');
  s.undo();
  const state=read(s),config={destination:'',name:'Index',start:'A1',back:'A1'};
  assert.equal(state.nextSheetId,id(3));
  batch(s,directoryPlan(state,config,zh));
  verify(s,book=>{
    assert.equal(cell(book,3,'A2').value,'Budget');
    assert.equal(sheet(book,1).hyperlinks[0].location,"'Index'!A2");
  });
  s.close();
});

test('V070 duplicate, invalid and empty names rejected as a group, suffix, delete, replace and name swaps',()=>{
  const s=workbook('A','QA');
  batch(s,[set(1,'A1',9),formula(2,'B1','A!A1')]);
  const {sheets}=read(s);
  for(const invalid of ['qa','','  ',"'bad",'bad/','bad:','[bad]', 'a'.repeat(32)])
    assert.throws(()=>renamePlan(sheets,[invalid,'QA'],zh));
  assert.deepEqual(names(s),['A','QA']);
  assert.deepEqual(renamePreview(sheets,{mode:'add',suffix:true,to:'x'}),['Ax','QAx']);
  assert.deepEqual(renamePreview(sheets,{mode:'remove',from:'Q'}),['A','A']);
  assert.deepEqual(renamePreview(sheets,{mode:'replace',from:'Q',to:'$&'}),['A','$&A']);
  batch(s,renamePlan(sheets,['QA','QQA'],zh));
  verify(s,book=>{assert.deepEqual(names(book),['QA','QQA']);assert.equal(cell(book,2,'B1').value,9)});
  s.undo();
  batch(s,renamePlan(sheets,['QA','A'],zh));
  verify(s,book=>{assert.deepEqual(names(book),['QA','A']);assert.equal(cell(book,2,'B1').value,9)});
  s.close();
});

test('V038 exclude formulas, shape-only, hyperlink-only, note-only and hidden sheets, retain last visible sheet',()=>{
  const s=workbook('Review');
  const candidates=()=>blankCandidates(read(s).sheets,id(1));
  assert.deepEqual(candidates(),[]);
  for(const name of ['Formula','Object','Note','Link','Blank','Hidden'])s.apply({kind:'workbook.addSheet',name});
  assert.deepEqual(candidates().map(x=>x.id),[2,3,4,5,6,7].map(id));
  batch(s,[formula(2,'C1','""'),
    {kind:'sheet.addShape',sheetId:id(3),geometry:'rect',name:'Example',anchor:{kind:'oneCell',from:{row:2,column:2},width:80,height:55}},
    {kind:'sheet.setComment',sheetId:id(4),cell:'B1',author:'Local',text:{kind:'plain',text:'Note'}},
    {kind:'sheet.setHyperlink',sheetId:id(5),range:'B7',location:"'Formula'!A1"},
    {kind:'workbook.setSheetState',sheetId:id(7),state:'hidden'}]);
  assert.deepEqual(candidates().map(x=>x.name),['Review','Blank']);
  batch(s,candidates().map(({id:sheetId})=>({kind:'workbook.deleteSheet',sheetId})));
  verify(s,book=>{
    assert.deepEqual(names(book),['Formula','Object','Note','Link','Hidden']);
    assert.equal(sheet(book,3).drawings.length,1);assert.equal(sheet(book,4).comments.length,1);
    assert.deepEqual(blankCandidates(read(book).sheets,id(2)),[]);
  });
  s.undo();assert.equal(names(s).length,7);s.close();
});

// Opt in with XLSX_TEST_CHROME=/path/to/chrome. Only a disposable browser
// profile and a self-contained local fixture are used.
if(process.env.XLSX_TEST_CHROME)test('V038 V068–070 desktop and narrow dialog controls',async()=>{
  const {checkDialogs}=await import('./xlsx-sheet-dialog.mjs');
  await checkDialogs('sheet-organize-tools',run);
});
async function run(){
 try{
  const zh={app:{language:'zh-CN',act:f=>f(),tr:k=>k==='confirm'?'确认':'取消'},label:([cn])=>cn};
  const book={sheets:['Cases','Zinc','Alpha'].map((name,i)=>({id:'s'+i,name,visible:true,blank:i!==1})),expected:{id:'demo',generation:1},locked:false,nextSheetId:'s3'};
  const updates=[];
  const menu=tools.sheetOrganizeTools(zh,()=>({sheet:'s0',cell:'C5'}),async req=>({content:{...book,sheets:book.sheets.map((s,i)=>({...s,backConflict:i!==1||req.back!=='$A$1'?undefined:'A1'}))}}),async c=>updates.push(c));
  const pause=()=>new Promise(r=>setTimeout(r,10)),dialog=()=>document.querySelector('dialog[open]');
  const check=(ok,why)=>{if(!ok)throw Error(why)};
  const press=k=>dialog().querySelector('button[aria-label="'+k+'"]').click();
  const open=async i=>{menu[i].run();await pause();const d=dialog();check(d&&d.scrollWidth<=d.clientWidth,'overflow '+i)};
  const enter=async (k,v)=>{const e=dialog().querySelector('[aria-label="'+k+'"]');e.value=v;e.dispatchEvent(new Event('input',{bubbles:true}));await pause()};
  const confirm=async()=>{press('确认');await pause();check(!dialog(),'dialog not closed')};
  await open(1);const list=dialog().querySelector('select');
  const order=()=>Array.from(list.options,o=>o.text).join();
  press('下移');check(order()==='Zinc,Cases,Alpha','down');press('上移');check(order()==='Cases,Zinc,Alpha','up');
  press('降序');check(order()==='Zinc,Cases,Alpha','desc');press('重置');check(order()==='Cases,Zinc,Alpha','reset');
  press('升序');check(order()==='Alpha,Cases,Zinc','asc');await confirm();check(updates[0][0].sheetId==='s2','sort');
  await open(2);await enter('输入内容','QA');check(dialog().innerText.includes('QACases'),'rename preview');
  press('删除');await enter('查找内容','C');check(dialog().innerText.includes('ases'),'remove');
  press('替换');await enter('输入内容','T');check(dialog().innerText.includes('Tases'),'replace');
  press('添加');await enter('输入内容','/');check(dialog().querySelector('.primary-button').disabled,'invalid');
  await enter('输入内容','QA');await confirm();check(updates[1][0].name==='QACases','rename apply');
  await open(0);check(dialog().innerText.includes('Zinc!A1')&&dialog().querySelector('.primary-button').disabled,'conflict');
  dialog().querySelector('[type=checkbox]').click();await pause();await confirm();
  check(updates[2].length===5&&updates[2][0].name==='Sheet1','index');
  await open(0);await enter('保存位置','s0');await enter('返回链接位置','B2');await confirm();
  check(updates[3].length===7&&updates[3][0].startCell==='C5','existing index');
  await open(3);check(dialog().innerText.includes('2 / 2'),'cleanup');dialog().querySelector('[type=checkbox]').click();
  await confirm();check(updates[4].length===1&&updates[4][0].sheetId==='s2','cleanup apply');
  document.body.innerText='UI_OK';
 }catch(e){document.body.innerText='UI_ERROR '+e.stack}
}
