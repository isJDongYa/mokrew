import assert from 'node:assert/strict';
import { copyFileSync,readFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { hiddenRows,ruleSummary,singleOrder,sortOrder,sortFilterFixture,verifyWorkbook } from './check-xlsx-sort-and-filters.mjs';

export const xlsxSortFilterFixtures = [sortFilterFixture];
const ribbon='.document-ribbon:not([hidden])';
const grid='.worksheet-grid:not([hidden])';
const form='.form-popover';
const multilevel=form+'.sheet-multilevel-sort';
const selector=(part,label)=>part+'[aria-label='+JSON.stringify(label)+']';
const gridCell=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
const field=label=>selector(form+' :is(input, select)',label);
const button=label=>selector(ribbon+' button',label);
const action=label=>selector('[role=menuitem]',label);
const tab=label=>selector(ribbon+' [role=tab]',label);

export async function checkXlsxSortFilter({openOffice,activeDocument,reopenSavedOffice,saveDocument,evaluate,until,gridValue,project,
  host,tree,ui,hit,valueOf,waitForForm,resize,shot,call,passed,savedChecklistSamples}) {
  const runtime=join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(runtime).href);
  const path=join(project,sortFilterFixture);
  const before=readFileSync(path);
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const exists=(target)=>evaluate('Boolean('+ui(target)+')');
  const wait=(target,detail)=>until(()=>exists(target),detail);
  const gone=(target,detail)=>until(async()=>!(await exists(target)),detail);
  const show=(sheet,ref,value)=>gridValue(sheet,ref,value);
  const edit=()=>hit('open worksheet edit mode','.document-mode[aria-label="编辑"]');
  const data=()=>hit('open native Data options',tab('数据'));
  const escape=()=>call('Input.dispatchKeyEvent',{type:'keyDown',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  const filterButton=letter=>selector(grid+' button','筛选 '+letter+' 列');
  const change=async (label,invoke)=>{
    const revision=(await status()).revision;
    await invoke();
    await until(async()=>(await status()).revision>revision,label);
  };
  async function details() {
    await show('Saved rules','A1','Saved native inspection rules');
    for (const [column,kind,expected] of ruleSummary) {
      await hit('inspect saved native '+kind+' filter',filterButton(column));
      const details='.worksheet-filter-details[data-criteria='+JSON.stringify(kind)+']';
      await until(()=>evaluate(ui(details)+'?.textContent.includes('+JSON.stringify(expected)+')'),
        'visible '+kind+' filter displays its original SpreadsheetML criteria');
      await shot('xlsx-89-read-native-'+kind+'-rule');
      await escape();
      await gone(details,'close filter inspection');
    }
  }

  await resize(1760,980);
  await openOffice(sortFilterFixture,grid);
  await details();
  await show('Priority ledger','A1','Outbound priority ledger');
  await edit();
  await data();
  await hit('open numeric single-column sort',button('排序'));
  await valueOf(field('区域'),'A3:D8');
  await valueOf(field('区域内列号'),'2');
  await change('perform a native numeric sort',()=>hit('submit numeric sort',form+' button[type=submit]'));
  await waitForForm();
  for (const [index,load] of singleOrder.entries()) await show('Priority ledger','C'+(4+index),load);
  await hit('open multi-key sort',button('多列排序'));
  const levels=multilevel+' .sheet-sort-level';
  await wait(levels+' select','saved native single-key priority preloads into dialog');
  await hit('add second sort key',selector(multilevel+' button','添加排序层级'));
  await hit('add third sort key',selector(multilevel+' button','添加排序层级'));
  for (const [i,column,order] of [[1,'1','ascending'],[2,'2','descending'],[3,'3','descending']]) {
    const row=levels+':nth-child('+i+')';
    await valueOf(selector(row+' select','排序列'),column);
    await valueOf(selector(row+' select','顺序'),order);
  }
  await shot('xlsx-89-ordered-sort-conditions');
  await change('apply priority, score and load order',()=>hit('sort with all levels',multilevel+' button[type=submit]:not(:disabled)'));
  await waitForForm();
  for (const [index,load] of sortOrder.entries()) await show('Priority ledger','C'+(4+index),load);
  await show('Priority ledger','D4','56.00');
  await show('Priority ledger','E4','External notes 4');
  assert.equal(await evaluate('getComputedStyle('+ui(gridCell('C4'))+').backgroundColor'),'rgb(221, 135, 60)');

  await show('Color gates','A1','Color gates and manual row holds');
  await show('Color gates','A6','Amber review');
  await gone(gridCell('A5'),'authored manually hidden row is not painted');
  await data();
  await hit('open the real Color filter',button('按颜色筛选'));
  await valueOf(field('区域'),'A3:C7');
  await valueOf(field('区域内列号'),'2');
  await valueOf(field('颜色'),'#72bb7f');
  await change('save the selected RGB filter',()=>hit('apply green cell-fill filter',form+' button[type=submit]'));
  await waitForForm();
  await show('Color gates','A4','Continue');
  await show('Color gates','A7','Second clear');
  await gone(gridCell('A6'),'colored filter excludes amber row');
  await saveDocument();
  const bytes=readFileSync(path), saved=open(path,bytes);
  verifyWorkbook(saved,before,bytes);
  saved.close();
  if(savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-89-rendered-native-sort-and-filter.xlsx'));

  await reopenSavedOffice(sortFilterFixture,grid);
  await details();
  await show('Priority ledger','C4','Log-D');
  await show('Priority ledger','C8','Log-E');
  await edit();
  await data();
  await hit('open persisted sort levels without editing',button('多列排序'));
  await until(()=>evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(levels)}),row=>
    Array.from(row.querySelectorAll('select'),entry=>entry.value)).map(pair=>pair.join(':')).join(',') === "1:ascending,2:descending,3:descending"`),
  'native sort order survives desktop close and reopen');
  await hit('close saved sort levels',selector(multilevel+' button','取消'));

  await show('Color gates','A7','Second clear');
  await gone(gridCell('A6'),'saved color filter still hides the amber row');
  await hit('open saved color column actions',filterButton('B'));
  await change('clear only the color filter',()=>hit('clear the saved color filter',selector('.worksheet-filter-picker button','清除本列筛选')));
  await show('Color gates','A6','Amber review');
  await gone(gridCell('A5'),'clearing filter leaves the manually hidden row untouched');
  await shot('xlsx-89-manual-hide-after-clearing-color');
  await saveDocument();
  const cleared=open(path,readFileSync(path));
  assert.deepEqual(hiddenRows(cleared,3),[5]);
  cleared.close();
  await reopenSavedOffice(sortFilterFixture,grid);
  await show('Color gates','A6','Amber review');
  await gone(gridCell('A5'),'manual hidden row remains after saving the cleared filter and reopening');
  if(savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-89-manual-row-preserved.xlsx'));
  passed('XLSX-P108','XLSX-P148','XLSX-P149','XLSX-P150','XLSX-P151','XLSX-P152','XLSX-P154','XLSX-E187','XLSX-E188','XLSX-E189');
}
