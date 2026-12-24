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
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
const base=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime');
const {createEmptyXlsxDocumentSession:blank,createXlsxDocumentSession:open}=await import(pathToFileURL(resolve(base,'session.js')));
const name='blank-rows.xlsx',sheet='workbook:sheet:1',options={preview:false};
const value=(s,addr)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:sheet,cell:addr}}).xlsx.cell;
test('V039 whole-row coverage, hidden rows, formulas, shifting references, undo and both compilers',()=>{
  const book=blank(name,options);
  try{
    const plan={view:'blank-rows',sheet,range:'A1:B12'};
    const set=(cell,value,formula)=>({kind:'sheet.setCell',sheet,cell,value,...(formula&&{formula:{kind:'normal',text:formula}})});
    book.apply({kind:'document.batch',commands:[set('A1',null,'A10+2'),set('Z4','outside'),set('A5',null,'""'),set('B6',0),
      {kind:'sheet.setRowProperties',sheetId:sheet,row:7,hidden:true},set('A10',40),
      {kind:'sheet.setComment',sheetId:sheet,cell:'C9',author:'Sample',text:{kind:'plain',text:'Keep this note'}}]});
    const {spans,expected}=book.readWorkbookView(plan);
    assert.deepEqual(spans,[{startRow:8,count:1},{startRow:2,count:2}]);
    book.apply({kind:'document.batch',commands:spans.map(item=>({kind:'sheet.deleteRows',sheetId:sheet,...item}))});
    assert.throws(()=>book.readWorkbookView({...plan,expected}));
    for(const mode of ['incremental','full']){
      const after=open(name,book.compile({mode}).bytes,options);
      try{
        assert.equal(value(after,'A1').formula.text,'A7+2');
        assert.equal(value(after,'A7').value,40);
        assert.equal(value(after,'Z2').value,'outside');
        assert.equal(value(after,'A3').formula.text,'""');
        assert.equal(value(after,'B4').value,0);
        assert.equal(after.ast().worksheets.get(sheet).comments[0].reference,'C6');
        assert.deepEqual(after.readWorkbookView(plan).spans,[]);
      }finally{after.close()}
    }
    book.undo();
    assert.equal(value(book,'A1').formula.text,'A10+2');
    assert.deepEqual(book.readWorkbookView(plan).spans,spans);
    book.redo();
    assert.equal(value(book,'A1').formula.text,'A7+2');
  }finally{book.close()}
});
if(process.env.XLSX_TEST_CHROME)test('V039 no row, cancel, change and confirm in narrow and desktop dialogs',async()=>{
  const {checkDialogs}=await import('./xlsx-sheet-dialog.mjs');
  await checkDialogs('sheet-blank-rows',async()=>{
    const check=v=>{if(!v)throw new Error('assertion')};
    let spans=[],commands,current={range:'A1:B6',sheet:'sheet'},revision={generation:1};
    const app={label:p=>p[0],app:{act:fn=>fn()}};
    const item=tools.sheetBlankRows(app,()=>current,async request=>{
      if(request.expected&&request.expected!==revision)throw Error('stale');
      return {spans,expected:revision};
    },async batch=>{commands=batch});
    const dialog=()=>document.querySelector('dialog[open]');
    const click=async text=>{dialog().querySelector('button[aria-label="'+text+'"]').click();await new Promise(r=>setTimeout(r,20))};
    await item.run();check(dialog().innerText.includes('未发现空行'));await click('取消');
    spans=[{startRow:5,count:1},{startRow:2,count:2}];
    await item.run();check(dialog().innerText.includes('2–3, 5')&&dialog().scrollWidth<=dialog().clientWidth);
    await click('取消');check(!commands);
    await item.run();revision={generation:2};await click('删除空行');
    check(!commands&&dialog().innerText.includes('stale'));await click('取消');
    await item.run();await click('删除空行');check(!dialog()&&commands.length===2&&commands[0].startRow===5);
    document.body.textContent='UI_OK';
  });
});
