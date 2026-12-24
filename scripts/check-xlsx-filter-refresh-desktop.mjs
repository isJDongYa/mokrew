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
import {sortFilterFixture as rules,sampleCriteria,hiddenRows,readGridCells} from './check-xlsx-sort-and-filters.mjs';

const pressure='xlsx-29-pressure-register-filters.xlsx';
const manual='unfiltered-29-pressure-register-filters.xlsx';
export const xlsxFilterRefreshFixtures=[rules,pressure,manual];
const grid='.worksheet-grid:not([hidden])';
const cell=ref=>grid+' td[data-cell="'+ref+'"]';
const bar='.worksheet-formula-editing > .worksheet-formula-input';
const ribbon='.document-ribbon:not([hidden]) ';
const button=name=>ribbon+'button[aria-label="'+name+'"]:not(:disabled)';
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');

export async function checkXlsxFilterRefresh({project,tree,activeDocument,host,ui,evaluate,until,openOffice,reopenSavedOffice,
  resize,gridValue,hit,mouseClick,pressEnter,valueOf,shot,saveDocument,savedChecklistSamples,toggleMax}) {
  const runtime=join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(runtime).href);
  const files=name=>readFileSync(join(project,name));
  const report={originals:Object.fromEntries(xlsxFilterRefreshFixtures.map(name=>[name,hash(files(name))])),actions:[],checks:[],saved:[]};
  let documentName=manual;
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const exists=target=>evaluate('Boolean('+ui(target)+')');
  const wait=(target,label=target)=>until(()=>exists(target),label);
  const frames=()=>evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  const edit=async()=>{
    if(!await exists(bar))await hit('edit the workbook','.document-mode[aria-label="编辑"]');
    await wait(bar);
    await frames();
  };
  const change=async(label,invoke,delta=1)=>{
    const before=await status();
    await invoke();
    const next=await until(async()=>{const state=await status();return state.revision!==before.revision&&state},label);
    assert.equal(next.cursor-before.cursor,delta,label);
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision==='+JSON.stringify(String(next.revision))),'paint '+label);
    await frames();
    report.actions.push({documentName,label,cursor:next.cursor,revision:next.revision});
  };
  const input=async(ref,value,display=String(value))=>{
    await mouseClick(cell(ref));
    await wait(cell(ref)+'.worksheet-active-cell');
    await change(ref+'='+value,()=>pressEnter(bar,String(value)));
    await until(()=>evaluate(ui(cell(ref))+'?.textContent.trim()==='+JSON.stringify(display)),ref+' shows '+display);
  };
  const apply=async()=>{
    const data=ribbon+'[data-office-tab="data"]';
    await wait(data);
    await mouseClick(data);
    await wait(button('重新应用'));
    await frames();
    await change('重新应用',()=>mouseClick(button('重新应用')));
  };
  const undo=()=>change('撤销',()=>mouseClick('.office-quick-actions button[aria-label="撤销"]:not(:disabled)'),-1);
  const redo=()=>change('重做',()=>mouseClick('.office-quick-actions button[aria-label="重做"]:not(:disabled)'));
  const summary=(visible,total)=>wait('.worksheet-filter-summary:not([hidden])[data-visible="'+visible+'"][data-total="'+total+'"]');
  const visible=async(refs,hidden)=>{
    for(const ref of refs)await wait(cell(ref));
    for(const ref of hidden)assert.equal(await exists(cell(ref)),false,ref+' should remain hidden');
  };
  const saved=(name,index,label,expectedHidden,expectedCells,expectedCriteria)=>{
    const bytes=files(name),session=open(name,bytes,{preview:false});
    try{
      const sheet=session.ast().worksheets.get('workbook:sheet:'+index);
      const actual=hiddenRows(session,index),map=readGridCells(session,index);
      assert.deepEqual(actual,expectedHidden);
      for(const [ref,expected] of Object.entries(expectedCells))assert.equal(map.get(ref).content.value,expected);
      const criteria=sheet.autoFilter.columns.map(c=>c.criteria);
      if(expectedCriteria)assert.deepEqual(criteria,expectedCriteria);
      assert.equal(Boolean(sheet.properties.filterMode),criteria.length>0);
      report.saved.push({label,sha256:hash(bytes),hiddenRows:actual,criteria,cells:expectedCells});
      if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,label+'.xlsx'),bytes);
    }finally{session.close()}
  };
  await resize(1700,970);
  // Build the pressure rule on a copy where row 14 is already known to be
  // manually hidden. A single hidden flag in an imported filtered book is ambiguous.
  await openOffice(manual,grid);
  await edit();
  await summary(12,14);
  await visible(['B5','B7','B13','B15'],['B2','B6','B14']);
  await mouseClick(grid+' button[aria-label="筛选 F 列"]');
  await hit('choose filter conditions','.worksheet-filter-picker button[aria-label="筛选条件"]');
  await hit('select the pressure interval','[role=menuitem][aria-label="按数值区间筛选"]');
  const minimum='.form-popover [aria-label="最小值（含）"]';
  await wait(minimum);
  await valueOf(minimum,'60');
  await valueOf('.form-popover [aria-label="最大值（含）"]','90');
  await change('pressure 60–90',()=>hit('apply the numerical interval','.form-popover button[type=submit]'));
  await summary(8,14);
  await input('F5',120,'120.00');
  await apply();
  await summary(7,14);
  await saveDocument();
  saved(manual,1,'29-manual-reapplied',[2,5,6,8,11,12,14,18,21],{F5:120});
  await reopenSavedOffice(manual,grid);
  await edit();
  await summary(7,14);
  await hit('show the Data tools',ribbon+'[data-office-tab="data"]');
  await wait(button('全部显示'));
  await frames();
  await change('全部显示',()=>mouseClick(button('全部显示')));
  await summary(12,14);
  await visible(['B4','B5','B7','B8','B13','B15'],['B2','B6','B14']);
  await shot('xlsx-29-known-manual-hides');
  await saveDocument();
  saved(manual,1,'29-manual-restored',[2,6,14,21],{F5:120},[]);
  await toggleMax(false);

  documentName=rules;
  await openOffice(rules,grid);
  await gridValue('Saved rules','D4','105');
  await edit();
  // Use the desktop renderer's local date, independently derive last month's half-open interval.
  const [year,month,day]=await evaluate('(()=>{const d=new Date();return [d.getFullYear(),d.getMonth(),d.getDate()]})()');
  const start=m=>(Date.UTC(year,m,1)-Date.UTC(1899,11,30))/86400000;
  const lower=start(month-1),upper=start(month),last=upper-1;
  report.localDate=[year,month+1,day].join('-');
  const expected=structuredClone(sampleCriteria);
  expected[3].filterValue=120;
  Object.assign(expected[4],{value:lower,maximumValue:upper});
  const rulesState=async(label,shown,criteria)=>{
    await summary(shown?1:0,2);
    await visible(['A3','A6',...(shown?['D4']:[])],shown?['A5']:['A4','A5']);
    const preview=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'});
    const actual=preview.content.workbook.sheets[1].autoFilter.columns.map(c=>c.criteria);
    assert.deepEqual(actual,criteria.map(c=>c.kind==='color'?{...c,displayColor:'#DD873C'}:c));
    report.checks.push({label,visibleRows:shown?[4]:[],rank:actual[3].filterValue,
      lastMonth:[actual[4].value,actual[4].maximumValue]});
  };
  await input('D4',120);
  await rulesState('rank edited',true,sampleCriteria);
  await apply();
  await rulesState('excluded by date',false,expected);
  await shot('xlsx-89-filter-excluded');
  await saveDocument();
  saved(rules,2,'89-excluded',[4,5],{D4:120},expected);
  await undo();
  await rulesState('old rules restored',true,sampleCriteria);
  await gridValue('Saved rules','D4','120');
  await shot('xlsx-89-filter-undone');
  await input('A4',46022);
  await input('E4',last);
  await apply();
  await rulesState('all criteria met',true,expected);
  await shot('xlsx-89-filter-included');
  await undo();
  await rulesState('undo thresholds only',true,sampleCriteria);
  await redo();
  await rulesState('redo new thresholds',true,expected);
  await saveDocument();
  saved(rules,2,'89-included',[5],{A4:46022,D4:120,E4:last},expected);
  await reopenSavedOffice(rules,grid);
  await gridValue('Saved rules','D4','120');
  await gridValue('Saved rules','E4',String(last));
  await visible(['A3','A4','A6'],['A5']);
  await shot('xlsx-89-filter-reopened');
  await toggleMax(false);

  documentName=pressure;
  await openOffice(pressure,grid);
  await edit();
  await summary(6,14);
  await visible(['B4','B5','B9'],['B2','B6','B7','B8']);
  await input('F5',120,'120.00');
  await apply();
  await summary(5,14);
  await visible(['B4','B9','B10'],['B2','B5','B6','B7','B8']);
  await shot('xlsx-29-filter-pressure');
  await undo();
  await summary(6,14);
  await visible(['B4','B5','B9'],['B2','B6','B7','B8']);
  await redo();
  await summary(5,14);
  const panel='.sheet-hidden-review ';
  const choose=async()=>{
    await mouseClick(button('全部显示'));
    await wait(panel+'input[data-hidden-row="14"]');
    const choices=await evaluate('Array.from(document.querySelectorAll(".sheet-hidden-review [data-hidden-row]"),i=>[+i.dataset.hiddenRow,i.checked])');
    assert.deepEqual(choices,[7,8,11,12,14,16,18].map(i=>[i,true]));
  };
  const prior=await status();
  await choose();
  await mouseClick(panel+'button[aria-label="取消"]');
  await until(()=>evaluate('!'+ui(panel.trim())),'dismiss the imported visibility choices');
  assert.equal((await status()).revision,prior.revision);
  await summary(5,14);
  await choose();
  await mouseClick(panel+'input[aria-label="全部保留"]');
  await mouseClick(panel+'input[data-hidden-row="14"]');
  await evaluate('Promise.all([...document.querySelectorAll(".popup-enter")].flatMap(el=>el.getAnimations()).map(a=>a.finished.catch(()=>{})))');
  await shot('xlsx-29-review-manual-hides');
  await change('全部显示并保留第十四行',()=>mouseClick(panel+'button.primary-button'));
  await summary(12,14);
  await visible(['B4','B5','B7','B8','B9','B13','B15'],['B2','B6','B14']);
  await shot('xlsx-29-manual-hiding');
  const priorSave=await status();
  await saveDocument();
  const afterSave=await status();
  console.log('save history', priorSave.cursor, afterSave.cursor);
  assert.equal(afterSave.cursor,priorSave.cursor,'saving the active pane must not consume the next undo after clearing filters');
  saved(pressure,1,'29-resolved',[2,6,14,21],{F5:120},[]);
  await undo();
  {
    const active=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'});
    const sheet=active.content.workbook.sheets[0];
    const location=await evaluate('JSON.stringify({edit:!!'+ui(bar)+',filter:'+ui('.worksheet-filter-summary')+'?.outerHTML,active:'+ui('td.worksheet-active-cell')+'?.dataset.cell})');
    console.log('undo after save',location,JSON.stringify({manual:sheet.manualHiddenRows,filtered:sheet.filteredHiddenRows,unknown:sheet.unattributedHiddenRows}));
    await shot('xlsx-29-undo-after-save');
  }
  await summary(5,14);
  await visible(['B4','B9'],['B2','B5','B6','B7','B8']);
  await saveDocument();
  saved(pressure,1,'29-reapplied',[2,5,6,7,8,11,12,14,16,18,21],{F5:120});
  await reopenSavedOffice(pressure,grid);
  await gridValue('Pressure register','B9','WU-070');
  await visible(['B4','B9','B10'],['B2','B5','B6','B7','B8']);
  await shot('xlsx-29-filter-reopened');
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'filter-refresh.json'),JSON.stringify(report,null,2)+'\n');
  await resize(1280,900);
  console.log('XLSX filter refresh',JSON.stringify(report.checks));
}
