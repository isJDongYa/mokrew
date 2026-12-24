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
import { copyFileSync,readFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { hiddenRows,readGridCells,ruleSummary,singleOrder,sortOrder,sortFilterFixture,verifyWorkbook } from './check-xlsx-sort-and-filters.mjs';

const tableFixture = 'xlsx-04-tables-validation-review.xlsx';
export const xlsxSortFilterFixtures = [sortFilterFixture,tableFixture];
const datesFixture='xlsx-08-date-system-value-types.xlsx';
export const xlsxFilterMonthFixtures=[datesFixture];
const ribbon='.document-ribbon:not([hidden])';
const grid='.worksheet-grid:not([hidden])';
const form='.form-popover';
const multilevel=form+'.sheet-multilevel-sort';
const nameBox='.worksheet-formula > input:first-child';
const selector=(part,label)=>part+'[aria-label='+JSON.stringify(label)+']';
const gridCell=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
const field=label=>selector(form+' :is(input, select)',label);
const button=label=>selector(ribbon+' button',label);
const action=label=>selector('[role=menuitem]',label);
const tab=label=>selector(ribbon+' [role=tab]',label);

export async function checkXlsxFilterMonths({activeDocument,evaluate,hit,host,mouseClick,openOffice,pressEnter,project,gridValue,
  reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until,valueOf,call}) {
  const sheet='workbook:sheet:1';
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const read=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet,
    rowStart:4,rowCount:5,columnStart:1,columnCount:3})).content.rows;
  const cells=async()=> (await read()).flatMap(row=>row.cells).map(cell=>
    [cell.ref,cell.value,cell.rawValue,cell.textKind,cell.formula,cell.style?.numberFormat,cell.style?.fontFamily,cell.style?.backgroundColor]);
  const workbook=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.workbook;
  const visible=count=>until(()=>evaluate('Boolean('+ui('.worksheet-filter-summary:not([hidden])[data-visible="'+count+'"][data-total="5"]')+')'),
    count+' of 5 rows are visible');
  const key=async(key,windowsVirtualKeyCode)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
  };
  const filter=selector(grid+' button','筛选 B 列');
  const picker='.worksheet-filter-picker:not(.worksheet-filter-months)';
  const months='.worksheet-filter-months';
  const check=key=>months+' [data-date-group='+JSON.stringify(key)+'] input';
  const history=caption=>hit(caption,'.office-quick-actions button:not(:disabled)[aria-label='+JSON.stringify(caption)+']');
  async function choose() {
    await mouseClick(filter);
    await until(()=>evaluate('Boolean('+ui(picker+' input[type=search]:not(:disabled)')+')'),'filter has loaded the actual column values');
    await hit('open native filter criteria',selector(picker+' button','筛选条件'));
    await hit('open spreadsheet month groups',action('按月份分组筛选')+':not(:disabled)');
    try {
      await until(()=>evaluate('Boolean('+ui(check('2025-09'))+' && '+ui(check('2025-10'))+' && '+ui(check(''))+')'),
        'September, October and the empty category are independently selectable');
    } catch (error) {
      const actual=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'filter-values',sheet,columnId:1})).content;
      const surface=await evaluate(ui(months)+'?.outerHTML.slice(0,2500)');
      throw new Error(error.message+' '+JSON.stringify({actual,surface}),{cause:error});
    }
  }
  await resize(1670,980);
  await openOffice(datesFixture,grid);
  await hit('edit the native 1904 workbook copy','.document-mode[aria-label="编辑"]');
  await until(()=>evaluate('Boolean('+ui('.worksheet-formula-editing')+' && '+ui(gridCell('B7'))+')'),'the editable date worksheet is painted');
  await mouseClick(gridCell('B7'));
  await until(()=>evaluate('Boolean('+ui(gridCell('B7')+'.worksheet-active-cell')+')'),'B7 is ready for the numeric date serial');
  await until(()=>evaluate('document.activeElement === '+ui(grid+' .worksheet-cell-input')+' && '+ui(grid)+'?.dataset.entryMode === "ready"'),
    'the physical cell selection focuses its ready-to-type input');
  await call('Input.insertText',{text:'44472'});
  await until(()=>evaluate(ui(grid+' .worksheet-cell-input')+'?.value === "44472"'),'the in-cell draft preserves the entered serial');
  await key('Enter',13);
  await until(async()=> (await cells()).some(item=>item[0]==='B7' && Number(item[2])===44472),
    'the original date workbook stores the numeric serial');
  await until(()=>evaluate('Boolean('+ui(grid+'[data-entry-mode="ready"]')+' && '+ui(gridCell('B8')+'.worksheet-active-cell')+')'),
    'the submitted cell refresh and Enter navigation finish before changing the format');
  await pressEnter(nameBox,'B7');
  await until(()=>evaluate('Boolean('+ui(gridCell('B7')+'.worksheet-active-cell')+')'),'reselect B7 after committing the date serial');
  await hit('open numeric formats',tab('开始'));
  const dateFormat=selector(ribbon+' select','数字格式')+':not(:disabled)';
  await until(()=>evaluate('Boolean('+ui(dateFormat)+')'),'numeric formatting controls reflect the active cell');
  await valueOf(dateFormat,'yyyy-mm-dd');
  try {
    await gridValue('Values','B7','2025-10-04');
  } catch (error) {
    const data=(await read()).flatMap(row=>row.cells).find(cell=>cell.ref==='B7');
    const surface=await evaluate('['+ui(nameBox)+'?.value, '+ui(dateFormat)+'?.value, '+ui(gridCell('B7'))+'?.textContent, document.querySelector("#notice")?.innerText]');
    throw new Error('Date format state for B7 '+JSON.stringify({data,surface}),{cause:error});
  }
  const serial=(await read()).flatMap(row=>row.cells).find(cell=>cell.ref==='B7');
  assert.equal(Number(serial.rawValue),44472);
  await pressEnter(nameBox,'A3:B8');
  await hit('open data filters',tab('数据'));
  await hit('create an autofilter using the existing rows',button('按值筛选'));
  await valueOf(field('区域'),'A3:B8');
  await valueOf(field('区域内列号'),'1');
  await valueOf(field('保留值（逗号分隔）'),'Date,Text,Boolean,Zero,Empty');
  await hit('enable the worksheet filter',form+' button[type=submit]');
  await visible(5);
  const ready=await status(), original=await cells();
  await choose();
  assert.ok(await evaluate(ui(check('2025-09'))+'?.checked && '+ui(check('2025-10'))+'?.checked && '+ui(check(''))+'?.checked'));
  await mouseClick(check('2025-09'));
  await key('Escape',27);
  await visible(5);
  assert.equal((await status()).revision,ready.revision);
  await choose();
  await mouseClick(check('2025-09'));
  await shot('xlsx-visual-085-native-month-groups');
  await hit('keep the selected month and the explicit blanks',selector(months+' button','确定')+':not(:disabled)');
  await visible(2);
  assert.equal((await status()).cursor,ready.cursor+1);
  assert.deepEqual(await cells(),original);
  assert.equal(await evaluate('Boolean('+ui(gridCell('A4'))+')'),false);
  await gridValue('Values','A7','Zero');
  await gridValue('Values','A8','Empty');
  await history('撤销');
  await visible(5);
  await gridValue('Values','A4','Date');
  await history('重做');
  await visible(2);
  const state=book=>book.sheets[0].autoFilter.columns.find(col=>col.columnId===1)?.criteria;
  const groups=criteria=>criteria.dateGroups.map(({year,month,grouping})=>[year,month,grouping]);
  const filtered=state(await workbook());
  assert.deepEqual(groups(filtered),[[2025,10,'month']]);
  assert.equal(filtered.blank,true);
  await saveDocument();
  await reopenSavedOffice(datesFixture,grid);
  await gridValue('Values','A7','Zero');
  const disk=state(await workbook());
  assert.deepEqual(groups(disk),[[2025,10,'month']]);
  assert.equal(disk.blank,true);
  assert.deepEqual(await cells(),original);
  if (savedChecklistSamples) copyFileSync(join(project,datesFixture),join(savedChecklistSamples,'xlsx-visual-085-native-month-filter-reopened.xlsx'));
  console.log('XLSX-085: 1904 date months and blanks in a real filter, cancellation, native stored criteria, preserved serials and undo/redo and reopen verified.');
}

export async function checkXlsxSortFilter({openOffice,activeDocument,reopenSavedOffice,saveDocument,evaluate,until,gridValue,project,
  host,tree,ui,hit,mouseClick,pressEnter,valueOf,waitForForm,resize,shot,call,passed,savedChecklistSamples,toggleMax}) {
  const runtime=join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(runtime).href);
  const path=join(project,sortFilterFixture);
  const before=readFileSync(path);
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const exists=(target)=>evaluate('Boolean('+ui(target)+')');
  const wait=(target,detail)=>until(()=>exists(target),detail);
  const gone=(target,detail)=>until(async()=>!(await exists(target)),detail);
  const show=(sheet,ref,value)=>gridValue(sheet,ref,value);
  const edit=async()=>{
    const marker='.worksheet-formula-editing';
    if (!await exists(marker)) await hit('open worksheet edit mode','.document-mode[aria-label="编辑"]');
    await wait(marker,'worksheet edit mode has loaded');
  };
  const data=()=>hit('open native Data options',tab('数据'));
  const escape=()=>call('Input.dispatchKeyEvent',{type:'keyDown',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  const filterButton=letter=>selector(grid+' button','筛选 '+letter+' 列');
  const filterCount=(visible,total)=>wait('.worksheet-filter-summary:not([hidden])[data-visible="'+visible+'"][data-total="'+total+'"]',
    'the status bar displays '+visible+' of '+total+' filter rows');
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
  await edit();
  await data();
  await show('Saved rules','A4');
  const initialRevision=(await status()).revision;
  await mouseClick(gridCell('C4'));
  await mouseClick('.worksheet-column-heads [data-axis="column"][data-index="3"]');
  await hit('plan a sort from the whole C column',button('按所选区域排序'));
  await wait(action('仅排序 C3:C5'),'the whole-column choice shows its actual used rows');
  await hit('choose the authored filter range',action('扩展到 A3:E5'));
  await until(()=>evaluate(ui(field('区域'))+'?.value === "A3:E5" && '+ui(field('区域内列号'))+'?.value === "3"'),
    'the authored range and the active sort column are explicit');
  await escape();
  await waitForForm();
  assert.equal((await status()).revision,initialRevision);

  await show('Priority ledger','A1','Outbound priority ledger');
  await data();
  await mouseClick(gridCell('B4'));
  await hit('plan a single-cell sort',button('按所选区域排序'));
  await wait(action('扩展到 A3:E8'),'an occupied neighbor is included in the proposed expansion');
  await shot('xlsx-visual-115-single-cell-sort-scope');
  await hit('keep the original single-cell scope',action('仅排序 B4'));
  await until(()=>evaluate(ui(field('区域'))+'?.value === "B4" && '+ui(field('首行为标题'))+'?.value === "no"'),
    'keeping the selection leaves the original cell and a single data row');
  await escape();
  await waitForForm();
  assert.equal((await status()).revision,initialRevision);

  await pressEnter(nameBox,'B4:B8');
  await hit('protect the numeric scores with a range validation rule',button('有效性'));
  await valueOf(field('允许'),'whole');
  await valueOf(field('最小值'),'0');
  await valueOf(field('最大值'),'100');
  await change('apply integer validation for all scores',()=>hit('save the score rule',form+' button[type=submit]'));
  await waitForForm();

  await pressEnter(nameBox,'A3:D8');
  await hit('open numeric single-column sort',button('按所选区域排序'));
  await hit('keep the record range and leave adjacent notes in place',action('仅排序 A3:D8'));
  await until(()=>evaluate(ui(field('区域'))+'?.value === "A3:D8" && '+ui(field('首行为标题'))+'?.value === "yes"'),
    'the original record scope and header row are visible');
  await valueOf(field('区域内列号'),'2');
  await change('perform a native numeric sort',()=>hit('submit numeric sort',form+' button[type=submit]'));
  await waitForForm();
  for (const [index,load] of singleOrder.entries()) await show('Priority ledger','C'+(4+index),load);
  await mouseClick(gridCell('B4'));
  await hit('open multi-key sort',button('多列排序'));
  await hit('expand to the established record range',action('扩展到 A3:D8'));
  const levels=multilevel+' .sheet-sort-level';
  await wait(levels+' select','saved native single-key priority preloads into dialog');
  await hit('add second sort key',selector(multilevel+' button','添加条件'));
  await hit('add third sort key',selector(multilevel+' button','添加条件'));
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
  await mouseClick(gridCell('B4'));
  const afterSort=(await status()).revision;
  await call('Input.insertText',{text:'101'});
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
  await wait('.sheet-validation-alert[data-severity="stop"]','the sorted score still enforces its validation rule');
  await escape();
  await gone('.sheet-validation-alert','cancel the blocked edit');
  assert.equal((await status()).revision,afterSort);
  await show('Priority ledger','B4','28');
  assert.equal(await evaluate('getComputedStyle('+ui(gridCell('C4'))+').backgroundColor'),'rgb(221, 135, 60)');
  const history = label => selector('.office-quick-actions button:not(:disabled)', label);
  await change('undo the entire multilevel sort in one transaction', () => hit('undo native sort', history('撤销')));
  for (const [index,load] of singleOrder.entries()) await show('Priority ledger','C'+(4+index),load);
  await show('Priority ledger','E4','External notes 4');
  await change('redo the entire multilevel sort in one transaction', () => hit('redo native sort', history('重做')));
  for (const [index,load] of sortOrder.entries()) await show('Priority ledger','C'+(4+index),load);
  await show('Priority ledger','D4','56.00');
  await show('Priority ledger','E4','External notes 4');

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
  await filterCount(2,4);
  assert.ok(await evaluate(ui('.worksheet-filter-summary')+'?.getAttribute("aria-label").includes("A3:C7")'));
  await change('undo only the applied color filter', () => hit('undo color filtering', history('撤销')));
  await show('Color gates','A6','Amber review');
  await gone(gridCell('A5'),'undoing color filter keeps the manually hidden row');
  await change('redo only the applied color filter', () => hit('redo color filtering', history('重做')));
  await gone(gridCell('A6'),'redone color filter excludes amber row');
  await filterCount(2,4);
  await saveDocument();
  const bytes=readFileSync(path), saved=open(path,bytes);
  verifyWorkbook(saved,before,bytes);
  const [scoreRule]=saved.ast().worksheets.get('workbook:sheet:1').dataValidations;
  assert.deepEqual([scoreRule.ranges,scoreRule.type,scoreRule.formula1,scoreRule.formula2],[['B4:B8'],'whole','0','100']);
  assert.equal(readGridCells(saved,1).get('B4').content.value,28);
  saved.close();
  if(savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-89-rendered-native-sort-and-filter.xlsx'));

  await reopenSavedOffice(sortFilterFixture,grid);
  await details();
  await show('Priority ledger','C4','Log-D');
  await show('Priority ledger','C8','Log-E');
  await edit();
  await data();
  await pressEnter(nameBox,'A3:D8');
  await hit('open persisted sort levels without editing',button('多列排序'));
  await until(()=>evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(levels)}),row=>
    Array.from(row.querySelectorAll('select'),entry=>entry.value)).map(pair=>pair.join(':')).join(',') === "1:value:ascending,2:value:descending,3:value:descending"`),
  'native sort order survives desktop close and reopen');
  await hit('close saved sort levels',selector(multilevel+' button','取消'));

  await show('Color gates','A7','Second clear');
  await gone(gridCell('A6'),'saved color filter still hides the amber row');
  await filterCount(2,4);
  await mouseClick('.worksheet-filter-summary');
  await change('clear all displayed filters from the status bar',()=>hit('clear every active column',action('清除全部筛选条件')));
  await show('Color gates','A6','Amber review');
  await filterCount(3,4);
  await gone(gridCell('A5'),'clear-all preserves visibility provenance');
  await change('undo clearing all visible filters',()=>hit('restore the color criterion',history('撤销')));
  await filterCount(2,4);
  await hit('open saved color column actions',filterButton('B'));
  await change('clear only the color filter',()=>hit('clear the saved color filter',selector('.worksheet-filter-picker button','清除筛选')));
  await show('Color gates','A6','Amber review');
  await gone(gridCell('A5'),'clearing filter leaves the manually hidden row untouched');
  await filterCount(3,4);
  await shot('xlsx-89-manual-hide-after-clearing-color');
  await saveDocument();
  const cleared=open(path,readFileSync(path));
  assert.deepEqual(hiddenRows(cleared,3),[5]);
  cleared.close();
  await reopenSavedOffice(sortFilterFixture,grid);
  await show('Color gates','A6','Amber review');
  await gone(gridCell('A5'),'manual hidden row remains after saving the cleared filter and reopening');
  if(savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-89-manual-row-preserved.xlsx'));

  await toggleMax(false);
  await openOffice(tableFixture,grid);
  await show('Review','C5','17.6');
  await edit();
  await data();
  await show('Review','C5','17.6');
  await mouseClick(gridCell('C5'));
  const tableRevision = (await status()).revision;
  const tableBytes = readFileSync(join(project,tableFixture));
  await hit('start sorting from the declared ReviewRecords table',button('按所选区域排序'));
  await hit('choose the table without extending past its boundaries',action('扩展到 A3:F21'));
  await until(()=>evaluate(ui(field('区域'))+'?.value === "A3:F21" && '+ui(field('区域内列号'))+'?.value === "3" && '
    +ui(field('首行为标题'))+'?.value === "yes"'),'the structured table has its declared boundaries, selected key and header');
  await shot('xlsx-visual-115-structured-table-sort-scope');
  await hit('attempt to sort the table with authored review objects',form+' button[type=submit]');
  await until(async()=> (await status()).revision!==tableRevision,'the table sort includes authored comments');
  await until(()=>evaluate('Boolean('+ui(gridCell('F4')+' .worksheet-review-marker')+')'),
    'the existing comment remains attached to the first record');
  await shot('sort-native-review-result');
  assert.deepEqual(readFileSync(join(project,tableFixture)),tableBytes);
  await escape();
  passed('XLSX-P108','XLSX-P148','XLSX-P149','XLSX-P150','XLSX-P151','XLSX-P152','XLSX-P154','XLSX-E187','XLSX-E188','XLSX-E189');
}
