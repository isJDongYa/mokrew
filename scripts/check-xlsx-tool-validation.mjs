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
const { directoryPlan } = await installed('growth.document.xlsx/dist/ui/sheet-organize-tools.js');

const sheetId='workbook:sheet:1',options={preview:false};
const identity={guid:'{5C82F2E8-967C-4324-93BE-06BA4D5D20AB}',dateTime:'2026-12-15T10:00:00.000Z',author:'mokrew'};
const setup=(errorStyle='stop',formula1='"ok,allowed"')=>{
  const s=blank('mixed.xlsx',options);
  s.apply({kind:'sheet.setDataValidation',sheetId,source:'base',type:'list',ranges:['A1'],formula1,
    showDropDown:false,allowBlank:false,showErrorMessage:true,errorStyle});
  s.apply({kind:'workbook.addSheet',name:'Removed'});s.undo();
  const snapshot=s.readWorkbookView({view:'sheet-organization'});
  assert.equal(snapshot.nextSheetId,'workbook:sheet:3');
  const commands=directoryPlan(snapshot,{name:'Index',destination:'',start:'A1',back:'A1'},zh=>zh);
  return {s,command:{kind:'document.batch',commands}};
};
const preview=(s,command)=>s.readWorkbookView({view:'validateInput',command});
const check=s=>{
  assert.deepEqual(s.ast().workbook.sheets.map(x=>x.name),['Sheet1','Index']);
  assert.equal(s.ast().worksheets.get('workbook:sheet:3').hyperlinks[0].location,"'Sheet1'!A1");
  assert.equal(s.ast().worksheets.get(sheetId).hyperlinks[0].location,"'Index'!A2");
};

test('Mixed directory and cell writes validate against the ordered draft, Stop cannot publish even with approval',()=>{
  for(const tagged of [false,true]){
    const {s,command}=setup(),before=s.state(),original=s.ast();
    const input=tagged?{...command,revisionIdentity:identity}:command;
    const {approval,issues}=preview(s,input);
    assert.deepEqual(issues.map(x=>[x.cell,x.severity,x.reason]),[['A1','stop','not-in-list']]);
    assert.equal(s.ast(),original);assert.deepEqual(s.state(),before);
    assert.throws(()=>s.apply({...input,validationApproval:approval}),{code:'XLSX_VALIDATION'});
    assert.equal(s.ast(),original);assert.deepEqual(s.state(),before);
    s.close();
  }
});

test('Warnings require an exact approval after the document bridge adds revision metadata',()=>{
  const {s,command}=setup('warning');
  const {approval,issues}=preview(s,command);
  assert.equal(issues[0].severity,'warning');
  assert.throws(()=>s.apply({...command,revisionIdentity:identity}),{code:'XLSX_VALIDATION'});
  assert.throws(()=>s.apply({...command,revisionIdentity:identity,validationApproval:{...approval,proof:'bad'}}),/changed/u);
  s.apply({...command,revisionIdentity:identity,validationApproval:approval});
  check(s);const saved=open('saved.xlsx',s.serialize(),options);check(saved);saved.close();
  s.undo();assert.equal(s.ast().workbook.sheets.length,1);
  assert.throws(()=>s.apply({...command,revisionIdentity:identity,validationApproval:approval}),/changed/u);
  s.close();
});

test('A valid mixed batch needs no approval and rolls back all writes together',()=>{
  const {s,command}=setup('stop','"返回目录,allowed"');
  assert.deepEqual(preview(s,command).issues,[]);
  s.apply({...command,revisionIdentity:identity});check(s);
  s.undo();assert.equal(s.ast().workbook.sheets.length,1);assert.equal(s.ast().worksheets.get(sheetId).hyperlinks.length,0);
  s.close();
});

if(process.env.XLSX_TEST_CHROME)test('Nested validation uses the native top layer, preserves its owner on retry, cancel and Escape',async()=>{
  const {checkDialogs}=await import('./xlsx-sheet-dialog.mjs');
  await checkDialogs('sheet-validation',run);
});
async function run(){
  try{
    const check=(ok,why)=>{if(!ok)throw Error(why)};
    const app={language:'zh-CN',tr:k=>k==='confirm'?'确认':'取消'};
    const owner=document.createElement('dialog');owner.innerHTML='<input value="A2:A5">';
    document.body.append(owner);owner.showModal();
    for(const [severity,button,expected] of [
      ['stop','重试','retry'],['warning','取消','cancelled'],['warning','Escape','cancelled'],
      ['warning','仍然输入','accepted'],['information','确认','accepted']]){
      const result=tools.promptSheetValidation(app,{cell:'A1',severity}).catch(error=>{
        check(error.code==='XLSX_VALIDATION_CANCELLED','unexpected rejection');return error.decision;
      });
      const modal=document.querySelector('.sheet-validation-alert:modal');
      check(modal&&modal.innerText.includes('A1'),'missing modal');
      if(button==='Escape')modal.requestClose();
      else{
        const control=modal.querySelector('button[aria-label="'+button+'"]');
        const r=control.getBoundingClientRect();
        check(document.elementFromPoint(r.left+r.width/2,r.top+r.height/2)===control,'button covered');
        control.click();
      }
      check(await result===expected,'wrong decision');
      check(owner.matches(':modal')&&owner.querySelector('input').value==='A2:A5','tool state lost');
    }
    owner.close();owner.remove();
    let popup,end;
    app.popups={open:(rect,node,replace,modal,side,onClose)=>{popup=node;end=onClose;document.body.append(node)},
      close:()=>{popup.remove();end()}};
    const result=tools.promptSheetValidation(app,{cell:'A1',severity:'stop'});
    popup.querySelector('button[aria-label="取消"]').click();
    check(await result==='cancelled','normal grid validation changed');
    document.body.innerText='UI_OK';
  }catch(e){document.body.innerText='UI_ERROR '+e.stack}
}
