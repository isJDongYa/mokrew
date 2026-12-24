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
import { createHash } from 'node:crypto';
import { readFileSync,writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { hiddenRows,readGridCells } from './check-xlsx-sort-and-filters.mjs';

const source='xlsx-04-tables-validation-review.xlsx',name='advanced-review-04.xlsx';
export const xlsxAdvancedFilterFixtures=[{source,name}];
const grid='.worksheet-grid:not([hidden])',cell=ref=>grid+' td[data-cell="'+ref+'"]';
const ribbon='.document-ribbon:not([hidden]) ',tool=label=>ribbon+'button[aria-label="'+label+'"]:not(:disabled)';
const bar='.worksheet-formula-editing > .worksheet-formula-input';
const form='.sheet-advanced-filter',input=key=>form+' input[name="'+key+'"]',choice=key=>form+' input[value="'+key+'"]';
const submit=form+' button[type=submit]',cancel=form+' button[aria-label="取消"]';
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const retained=[9,16,17,18,19,20,21],excluded=[4,5,6,7,8,10,11,12,13,14,15];

export async function checkXlsxAdvancedFilter({project,tree,mediaFixture,activeDocument,host,ui,evaluate,until,openOffice,reopenSavedOffice,
  resize,gridValue,hit,mouseClick,mousePoint,call,pressEnter,valueOf,shot,saveDocument,savedChecklistSamples}) {
  const runtime=join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(runtime).href);
  const bytes=()=>readFileSync(join(project,name)),original=()=>readFileSync(join(mediaFixture,'__echoink_document_fixtures__','xlsx',source));
  const report={source,sha256:hash(original()),actions:[],saved:[],checks:[]};
  assert.equal(hash(bytes()),report.sha256);
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const exists=target=>evaluate('Boolean('+ui(target)+')');
  const wait=(target,label=target)=>until(()=>exists(target),label);
  const frames=()=>evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  const edit=async()=>{
    if(!await exists(bar))await hit('edit the workbook','.document-mode[aria-label="编辑"]');
    await wait(bar);await frames();
  };
  const data=async()=>{
    await mouseClick(ribbon+'[data-office-tab="data"]');
    await wait(tool('筛选选项'));await frames();
  };
  const change=async(label,invoke,delta=1)=>{
    const before=await status();
    await invoke();
    const next=await until(async()=>{const state=await status();return state.revision!==before.revision&&state},label);
    assert.equal(next.cursor-before.cursor,delta,label);
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision==='+JSON.stringify(String(next.revision))),'paint '+label);
    await frames();
    report.actions.push({label,cursor:next.cursor,revision:next.revision});
  };
  async function select(ref){
    await wait(cell(ref));await frames();
    await mouseClick(cell(ref));
    await wait(cell(ref)+'.worksheet-active-cell');
    await frames();
  }
  const enter=async(ref,value)=>{
    await select(ref);
    await change(ref+'='+value,()=>pressEnter(bar,String(value)));
  };
  const undo=()=>change('撤销',()=>mouseClick('.office-quick-actions button[aria-label="撤销"]:not(:disabled)'),-1);
  const redo=()=>change('重做',()=>mouseClick('.office-quick-actions button[aria-label="重做"]:not(:disabled)'));
  const dialog=async()=>{
    await mouseClick(tool('筛选选项'));
    const item='[role=menuitem][aria-label="高级筛选"]';
    await wait(item);
    await mouseClick(item);
    await wait(form);await frames();
    await wait(choice('place')+':checked');
    await wait(input('out')+':disabled');
    await wait(input('expand')+':disabled');
    assert.equal(await evaluate(ui(input('list'))+'.value'),'Review!$A$3:$F$21');
  };
  const copy=async()=>{
    await mouseClick(choice('copy'));
    await wait(input('out')+':enabled');
    await wait(input('expand')+':enabled');
  };
  const preview=async(count,total=18)=>{
    await until(()=>evaluate(ui(form+' output')+'?.textContent==='+JSON.stringify(count+' / '+total)),'preview '+count+'/'+total);
    assert.equal(await evaluate(ui(form+' [role=alert]')+'.textContent'),'');
  };
  const pick=async(label,first,last=first,accept=true)=>{
    await mouseClick(form+' button[aria-label="选择'+label+'"]');
    await wait('.sheet-setup-picker');await frames();
    const a=await mousePoint(cell(first)),b=await mousePoint(cell(last));
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...a,button:'left',buttons:1,clickCount:1});
    if(last!==first)await call('Input.dispatchMouseEvent',{type:'mouseMoved',...b,button:'left',buttons:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...b,button:'left',clickCount:1});
    await frames();
    assert.equal(await evaluate(ui('.sheet-setup-picker input')+'.value'),first+(last===first?'':':'+last));
    await mouseClick('.sheet-setup-picker button[aria-label="'+(accept?'确定':'取消')+'"]');
    await until(async()=>!await exists('.sheet-setup-picker'),'finish '+label+' selector');
    await wait(cell('C5')+'.worksheet-active-cell');
    await frames();
  };
  const verify=async(label,filtered=false,unique=false)=>{
    await saveDocument();
    const data=bytes(),book=open(name,data,{preview:false});
    try{
      const sheet=book.ast().worksheets.get('workbook:sheet:1');
      const cells=readGridCells(book,1);
      const text=address=>{const c=cells.get(address)?.content;return c?.value?.text??c?.value};
      assert.equal(text('C9'),26);
      assert.equal(text('H4'),'Reading');
      assert.equal(text('H5'),'>=24.2');
      assert.deepEqual(hiddenRows(book,1),filtered?excluded:[]);
      const conditions=sheet.tables[0].filter.columns.filter(c=>c.criteria);
      assert.equal(conditions.length,filtered?1:0);
      if(filtered){
        assert.equal(conditions[0].columnId,2);
        assert.equal(conditions[0].criteria.kind,'custom');
        assert.equal(conditions[0].criteria.conditions[0].operator,'greaterThanOrEqual');
        assert.equal(conditions[0].criteria.conditions[0].value,'24.2');
      }
      const output=[];
      for(const [i,r] of [3,...retained].entries()){
        const row=[];
        for(let j=0;j<6;j++){
          const a='ABCDEF'[j]+r,b='JKLMNO'[j]+(i+4);
          assert.equal(text(b),text(a),b+' matches '+a);
          assert.equal(cells.get(b)?.styleIndex,cells.get(a)?.styleIndex,b+' style');
          row.push(text(b));
        }
        output.push(row);
      }
      assert.equal(text('J12'),undefined);
      assert.deepEqual(output.slice(1).map(row=>row[2]),[26,24.2,24.8,25.4,26,26.6,27.2]);
      if(unique)assert.deepEqual(['Q4','Q5','Q6','Q7','Q8'].map(text),['Station','North Pier','Outer Bay','Tide Beacon',undefined]);
      report.saved.push({label,sha256:hash(data),hiddenRows:hiddenRows(book,1),conditions,output,unique});
      if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,label+'.xlsx'),data);
    }finally{book.close()}
  };
  await resize(1728,1080);
  await openOffice(name,grid);
  await edit();
  await select('C5');await data();
  await change('开启表筛选',()=>mouseClick(tool('自动筛选')));
  await enter('C9',26);await enter('H4','Reading');await enter('H5','>=24.2');
  await select('C5');await data();
  const initial=await status();
  await dialog();await preview(18);
  await shot('xlsx-advanced-initial');
  await pick('列表区域','A3','F21');
  await pick('条件区域','H4','H5');
  await preview(7);
  await copy();await pick('复制到','J4');
  await preview(7);await shot('xlsx-advanced-copy');
  await mouseClick(cancel);
  assert.equal((await status()).revision,initial.revision);
  assert.equal(await gridValue('Review','J4'),'');
  report.checks.push('Three live range selections, preview and cancellation left the initial revision unchanged.');
  await dialog();await copy();
  await valueOf(input('condition'),'H4:H5');
  await valueOf(input('out'),'J4');
  await preview(7);
  await change('复制筛选结果',()=>mouseClick(submit));
  await gridValue('Review','J4','Record');await gridValue('Review','J11','RV-18');
  await shot('xlsx-advanced-copied');
  await undo();await gridValue('Review','J4','');
  await redo();await gridValue('Review','J4','Record');
  await verify('04-advanced-copy');await edit();
  await select('C5');await data();await dialog();
  assert.equal(await evaluate(ui(input('condition'))+'.value'),'Review!$H$4:$H$5');
  assert.equal(await evaluate(ui(input('out'))+'.value'),'Review!$J$4');
  await preview(7);
  await shot('xlsx-advanced-again');
  await change('就地筛选',()=>mouseClick(submit));
  await wait('.worksheet-filter-summary:not([hidden])[data-visible="7"][data-total="18"]');
  for(const r of retained)await wait(cell('A'+r));
  for(const r of excluded)assert.equal(await exists(cell('A'+r)),false);
  await shot('xlsx-advanced-applied');
  await verify('04-advanced-applied',true);
  await reopenSavedOffice(name,grid);await edit();
  await gridValue('Review','A9','RV-6');
  await select('C9');await data();
  await wait(tool('全部显示'));
  await change('全部显示',()=>mouseClick(tool('全部显示')));
  for(const r of [...excluded,...retained])await wait(cell('A'+r));
  await shot('xlsx-advanced-restored');
  await verify('04-advanced-restored');await edit();
  await select('C5');await data();await dialog();await copy();
  const restored=await status();
  await valueOf(input('condition'),'H4:H5');await valueOf(input('out'),'J4');
  const error=form+' [role=alert]';
  await until(()=>evaluate(ui(error)+'.textContent.includes("已有数据")'),'occupied target blocked');
  await mouseClick(input('expand'));await preview(7);
  await valueOf(input('out'),'A3');
  await until(()=>evaluate(ui(error)+'.textContent.includes("不能覆盖")'),'overlap with source blocked');
  await mouseClick(submit);await frames();
  assert.equal((await status()).revision,restored.revision);
  await mouseClick(input('expand'));
  await valueOf(input('condition'),'');await valueOf(input('out'),'Q4');
  await pick('列表区域','A3','A21',false);
  await pick('列表区域','B3','B21');
  await preview(18);
  await mouseClick(input('unique'));await preview(3);
  await shot('xlsx-advanced-unique');
  await change('仅复制不重复的站点',()=>mouseClick(submit));
  await verify('04-advanced-unique',false,true);
  await reopenSavedOffice(name,grid);
  await gridValue('Review','Q7','Tide Beacon');
  assert.equal(hash(original()),report.sha256);
  report.checks.push('Copy, undo and redo, saved in-place filter, show all, overwrite protection, cancelled picker, unique stations and saved reopen.');
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'advanced-filter.json'),JSON.stringify(report,null,2)+'\n');
  await resize(1280,900);
  console.log('XLSX advanced filter',JSON.stringify(report.checks));
}
