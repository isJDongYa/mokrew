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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const file = 'xlsx-86-structured-table-lifecycle.xlsx';
const sheetLabel = 'Supply intake';
const grid = '.worksheet-grid';
const nameBox = '.worksheet-formula > input:first-child';
const formulaBox = '.worksheet-formula-input';
const ribbon = '.document-ribbon:not([hidden])';
const tableTab = ribbon + ' [role=tab][aria-label="表格工具"]';
const cell = address => grid + ' td[data-cell=' + JSON.stringify(address) + ']';
export const xlsxStructuredTableFixtures = [file];

export async function checkXlsxTableResize({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,
  gridValue,project,host,ui,hit,pressEnter,mousePoint,call,valueOf,waitForForm,resize,shot,savedChecklistSamples}) {
  const handle = '.worksheet-table-resize:not([hidden])';
  const edge = target=>cell(target)+' .worksheet-table-boundary';
  const command = label=>ribbon+' button[aria-label='+JSON.stringify(label)+']';
  const tab = label=>ribbon+' [role=tab][aria-label='+JSON.stringify(label)+']';
  const status = async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const sheetModel = async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'}))
    .content.workbook.sheets.find(sheet=>sheet.name===sheetLabel);
  const select = async ref=>{
    const revision = String((await status()).revision);
    await until(()=>evaluate(ui(grid+'[data-document-revision='+JSON.stringify(revision)+']')+' && '+ui('.worksheet-formula-editing')),
      'the native worksheet is ready to select '+ref);
    await pressEnter(nameBox,ref);
    const [first,last]=ref.split(':');
    await until(()=>evaluate(ui(nameBox)+'?.value === '+JSON.stringify(first)),'the table selection starts at '+first);
    if(last)await until(()=>evaluate('Boolean('+ui(cell(last)+'[aria-selected="true"]')+')'),'the table selection contains '+last);
  };
  const current = async range=>until(async()=> (await sheetModel()).tables.find(table=>table.displayName==='CoatingIntake')?.range===range,
    'the native table range is '+range);
  const create = async (range,name)=>{
    await hit('open Insert tab',tab('插入'));
    await hit('create a structured table',command('表格'));
    const form = label=>'.form-popover [aria-label='+JSON.stringify(label)+']';
    await until(()=>evaluate('Boolean('+ui(form('区域'))+')'),'the current-region request has populated the table dialog');
    for (const [label,value] of [['区域',range],['表名',name]]) await valueOf(form(label),value);
    for(const label of ['首行是表头','筛选按钮'])if(await evaluate(ui(form(label))+'.checked'))await hit('create without '+label,form(label));
    await hit('commit '+name,'.form-popover button[type=submit]');
    await waitForForm();
  };
  const key = async (key,windowsVirtualKeyCode)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
  };
  const history = label=>hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  const move = async destination=>{
    const start = await until(()=>mousePoint(handle),'the table has a visually reachable resize handle');
    const target = await until(()=>mousePoint(cell(destination)),'the table size destination '+destination+' is visible');
    assert.equal(await evaluate('getComputedStyle('+ui(handle)+').cursor'),'nwse-resize');
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...start});
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...start,button:'left',buttons:1,clickCount:1});
    for (const portion of [.3,.7,1]) await call('Input.dispatchMouseEvent',{type:'mouseMoved',
      x:start.x+(target.x-start.x)*portion,y:start.y+(target.y-start.y)*portion,button:'left',buttons:1});
    return ()=>call('Input.dispatchMouseEvent',{type:'mouseReleased',...target,button:'left',clickCount:1});
  };
  await resize(1750,960);
  await openOffice(file,grid);
  await gridValue(sheetLabel,'E12','777');
  await hit('edit the structured table fixture','.document-mode[aria-label="编辑"]');
  await create('A4:C7','CoatingIntake');
  await current('A4:C7');
  await create('G4:H6','ResizeConflict');
  await select('C10:C11');
  await hit('open Home ribbon',tab('开始'));
  await hit('show merge options',command('合并选项'));
  await hit('merge two empty cells','[role=menuitem][aria-label="合并单元格"]:not(:disabled)');
  await until(async()=> (await sheetModel()).merges.some(merge=>merge.endRow===11 && merge.endColumn===3),'the native workbook contains the merged obstacle');
  await select('C7');
  await until(()=>evaluate('Boolean('+ui(handle)+' && '+ui(edge('A4'))+' && '+ui('.worksheet-fill-handle:not([hidden])')+')'),
    'the active table boundary, resize handle and ordinary fill handle are visible at once');
  const both = await evaluate(`(() => {
    const grip=${ui(handle)}.getBoundingClientRect(), fill=${ui('.worksheet-fill-handle')}.getBoundingClientRect();
    return grip.right<=fill.left || grip.bottom<=fill.top;
  })()`);
  assert.ok(both,'the table resize handle has its own physical hit region');
  const original = await status();
  for (const [destination,reason] of [['G7','另一张表格'],['C10','合并单元格']]) {
    const release = await move(destination);
    await until(()=>evaluate('Boolean('+ui('.worksheet-table-boundary[data-preview][data-blocked]')+')'),
      'the invalid target is marked inside the grid');
    await release();
    await until(()=>evaluate(ui('#notice')+'?.textContent.includes('+JSON.stringify(reason)+')'),'the native table guard identifies '+reason);
    assert.equal((await status()).revision,original.revision);
    await current('A4:C7');
  }
  let release = await move('C8');
  await until(()=>evaluate(ui('.worksheet-entry-status')+'?.textContent.includes("A4:C8") && Boolean('+ui(edge('C8')+'[data-preview]')+')'),
    'the lower table edge and exact new range follow the pointer');
  await shot('xlsx-visual-087-table-resize-preview');
  await evaluate('window.dispatchEvent(new Event("blur"))');
  await release();
  assert.equal((await status()).revision,original.revision);
  await current('A4:C7');
  release = await move('C8');
  await key('Escape',27);
  await release();
  await current('A4:C8');
  assert.equal((await status()).cursor,original.cursor+1);
  await history('撤销');
  await current('A4:C7');
  await history('重做');
  await current('A4:C8');
  await gridValue(sheetLabel,'A8','Larch');
  await gridValue(sheetLabel,'E12','777');
  await saveDocument();
  await reopenSavedOffice(file,grid);
  await current('A4:C8');
  await gridValue(sheetLabel,'A8','Larch');
  await gridValue(sheetLabel,'E12','777');
  assert.equal((await sheetModel()).tables.find(table=>table.displayName==='ResizeConflict')?.range,'G4:H6');
  if (savedChecklistSamples) copyFileSync(join(project,file),join(savedChecklistSamples,'xlsx-visual-087-table-resized.xlsx'));
  console.log('XLSX-087: independent table and fill handles, size preview, merge and table conflicts, cancel, undo/redo and reopen checked.');
}

export async function checkXlsxStructuredTable({ openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until,
  gridValue, project, host, tree, ui, hit, pressEnter, mouseClick, mousePoint, call, valueOf, waitForForm, resize, shot, passed, savedChecklistSamples }) {
  const runtime = join(tree, 'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
  const { createXlsxDocumentSession } = await import(pathToFileURL(runtime).href);
  const path = join(project,file);
  const initial = readFileSync(path);
  const open = () => createXlsxDocumentSession(file,readFileSync(path));
  const source = createXlsxDocumentSession(file,initial);
  const sheet = source.ast().workbook.sheets.find(item => item.name === sheetLabel);
  const model = session => session.ast().worksheets.get(sheet.id);
  const parsedCell = (session,address) => model(session).cells.find(item => item.reference === address);
  const status = async () => host.runtime.dispatch('document.status',{ id:await activeDocument() });
  const show = (address,value) => gridValue(sheetLabel,address,String(value));
  const select = async address => {
    await pressEnter(nameBox,address);
    await until(() => evaluate('Boolean(' + ui(cell(address) + '.worksheet-active-cell') + ')'), 'select ' + address);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  };
  const editMode = async () => hit('edit table workbook','button.document-mode[aria-label="编辑"]');
  const command = label => ribbon + ' button[aria-label=' + JSON.stringify(label) + ']';
  const fields = label => '.form-popover [aria-label=' + JSON.stringify(label) + ']';
  const change = async (label, work) => {
    const before = (await status()).revision;
    await work();
    await until(async () => (await status()).revision > before,label);
  };
  const form = async (label, inputs) => {
    await hit('open ' + label, command(label));
    await until(()=>evaluate('Boolean('+ui(fields(Object.keys(inputs)[0]))+')'),'display fields for '+label);
    for (const [field,value] of Object.entries(inputs)) {
      const selector=fields(field);
      if(await evaluate(ui(selector)+'.type==="checkbox"')){
        if(await evaluate(ui(selector)+'.checked')!==(value==='yes'))await hit('set '+field,selector);
      }else await valueOf(selector,value);
    }
    await change(label, () => hit('submit ' + label,'.form-popover button[type=submit]'));
    await waitForForm();
  };
  const tableTools = () => hit('show contextual table tools',tableTab);
  const tabState = expected => until(() => evaluate('Boolean(' + ui(tableTab) + ') === ' + expected), 'table tab visibility ' + expected);
  const toggle = label => change(label, () => hit(label,command(label)));
  const key = async (key,windowsVirtualKeyCode) => {
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
  };
  const suggestion = (kind,title) => '.worksheet-function-candidates [data-suggestion-kind='+JSON.stringify(kind)+'][aria-label^='+JSON.stringify(title+' · ')+']';
  const awaitSuggestion = async (kind,title,summary) => until(()=>evaluate(`(() => {
    const option = ${ui(suggestion(kind,title))};
    const hint = option?.closest('[role=listbox]')?.querySelector('.worksheet-candidate-hint');
    return option?.getAttribute('aria-selected') === 'true'
      && option.getAttribute('aria-description') === ${JSON.stringify(summary)}
      && ${ui(formulaBox)}?.getAttribute('aria-activedescendant') === option.id
      && hint?.getClientRects().length > 0 && hint.textContent === ${JSON.stringify(summary)};
  })()`),title+' displays the actual workbook reference scope');

  await resize(1700,960);
  await openOffice(file,grid);
  await show('A1','Harbor supply tracking');
  await show('A8','Larch');
  await editMode();
  await select('A4');
  await hit('open Insert tab',ribbon + ' [role=tab][aria-label="插入"]');
  await form('表格',{ '区域':'A4:C7','表名':'InventoryIntake','首行是表头':'no','筛选按钮':'no','自定义列名（逗号分隔）':'Station,Reading,Doubled' });
  await tabState(true);
  await tableTools();
  await form('调整表格大小',{ '表格范围':'A4:C8' });
  await toggle('标题行');
  await show('A3','Station');
  await show('B3','Reading');
  await show('C3','Doubled');
  await select('E11');
  await mouseClick(formulaBox);
  for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'a',code:'KeyA',windowsVirtualKeyCode:65,modifiers:4});
  await call('Input.insertText',{text:'=SUM(Inv'});
  try { await awaitSuggestion('table','InventoryIntake','Supply intake!A3:C8') }
  catch (error) {
    const state = await evaluate(`({value:${ui(formulaBox)}?.value, options:${ui('.worksheet-function-candidates')}?.textContent,
      mode:${ui(grid)}?.dataset.entryMode})`);
    throw new Error(error.message+' · '+JSON.stringify(state),{cause:error});
  }
  await key('Tab',9);
  await call('Input.insertText',{text:'Rea'});
  await awaitSuggestion('column','Reading','InventoryIntake · Supply intake');
  await shot('xlsx-visual-108-structured-column-scope');
  await key('Tab',9);
  await call('Input.insertText',{text:')'});
  await until(()=>evaluate(ui(formulaBox)+'?.value === "=SUM(InventoryIntake[Reading])"'),'the selected column is inserted with its native reference syntax');
  await key('Enter',13);
  await show('E11','61');
  await hit('undo the accepted structured formula','button[aria-label="撤销"]:not(:disabled)');
  await show('E11',parsedCell(source,'E11')?.content?.value ?? '');
  await hit('redo the accepted structured formula','button[aria-label="重做"]:not(:disabled)');
  await show('E11','61');
  await select('B5');
  await tableTools();
  await form('重命名当前列',{ '列名':'Count' });
  await show('B3','Count');
  await select('C6');
  await tableTools();
  await form('计算列公式',{ '公式':'=[@Count]*2' });
  await show('C5','28');
  await show('C8','12');
  const currentRowBar=async()=>{
    await select('C5');
    await until(()=>evaluate(ui(formulaBox)+'?.value==="=[@Count]*2"'),'current row formula in the entry bar');
  };
  await currentRowBar();
  await toggle('汇总行');
  await show('A9','汇总');
  await select('B9');
  const totals = cell('B9')+' .worksheet-table-total-button';
  const totalFunction = async (label)=>{
    await mouseClick(totals);
    await hit('choose '+label+' in the native total row','[role=menuitemradio][aria-label='+JSON.stringify(label)+']');
  };
  await totalFunction('求和');
  await show('B9','61');
  await show('C9','122');
  await show('E11','61');
  await shot('xlsx-86-table-design-with-calculated-totals');
  await saveDocument();

  const preserved = open();
  const [table] = model(preserved).tables;
  assert.equal(table.name,'InventoryIntake');
  assert.equal(table.range,'A3:C9');
  assert.equal(table.headerRowCount,1);
  assert.equal(table.totalsRowShown,true);
  assert.deepEqual(table.columns.map(item => item.name),['Station','Count','Doubled']);
  const stored='[[#This Row],[Count]]*2';
  assert.equal(table.columns[2].calculatedColumnFormula.text,stored);
  for(let row=4;row<=8;row++)assert.equal(parsedCell(preserved,'C'+row).formula.text,stored);
  assert.match(parsedCell(preserved,'E11').formula.text,/InventoryIntake\[Count\]/u);
  assert.equal(parsedCell(preserved,'B9').content.value,61);
  assert.equal(parsedCell(preserved,'C9').content.value,122);
  assert.equal(parsedCell(preserved,'E12').content.value,777);
  const decoder = new TextDecoder();
  assert.match(decoder.decode(unzipSync(readFileSync(path))[table.partPath]),/<autoFilter ref="A3:C8"/u);
  preserved.close();
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-86-with-native-table.xlsx'));

  await reopenSavedOffice(file,grid);
  await show('C9','122');
  await show('E11','61');
  await editMode();
  await currentRowBar();
  const beforeEntry=await status();
  await mouseClick(formulaBox);await key('Enter',13);
  assert.equal((await status()).revision,beforeEntry.revision);
  await select('B5');
  await tabState(true);
  const filter = '.worksheet-filter-picker[data-filter-range="A3:C8"]';
  const sticky = grid+' .worksheet-column-heads [data-index="2"][data-table-header]';
  const dropdown = sticky+' button[data-table-filter]';
  const scroll = grid+' .worksheet-scroll';
  const at=await mousePoint(scroll);
  await call('Input.dispatchMouseEvent',{type:'mouseWheel',...at,deltaX:0,deltaY:74});
  await until(()=>evaluate(ui(sticky+' .worksheet-table-heading-name')+'?.textContent === "Count"'),'the active table header replaces the ordinary B column label');
  const beforeFilter = await status();
  await mouseClick(dropdown);
  await until(()=>evaluate('Boolean('+ui(filter+' .worksheet-filter-choice[title="6"] input:not(:disabled)')+')'),
    'the sticky table button reads only the native table values');
  await mouseClick(filter+' .worksheet-filter-all input');
  await mouseClick(filter+' input[aria-label="搜索筛选值"]');
  await call('Input.insertText',{text:'6'});
  await until(()=>evaluate('document.querySelectorAll('+JSON.stringify(filter+' .worksheet-filter-choices .worksheet-filter-choice')+').length===1'),
    'search narrows the table list to one visible matching value');
  await mouseClick(filter+' .worksheet-filter-choice[title="6"] input');
  await hit('filter table records to value six',filter+' button[aria-label="确定"]');
  await show('B9','6');
  await show('C9','12');
  assert.equal((await status()).cursor,beforeFilter.cursor+1);
  await hit('undo the table-specific filter','button[aria-label="撤销"]:not(:disabled)');
  await show('C9','122');
  await hit('redo the table-specific filter','button[aria-label="重做"]:not(:disabled)');
  await show('C9','12');
  await select('B9');
  await totalFunction('计数');
  await show('B9','1');
  await hit('undo the chosen total function','button[aria-label="撤销"]:not(:disabled)');
  await show('B9','6');
  await hit('redo the chosen total function','button[aria-label="重做"]:not(:disabled)');
  await show('B9','1');
  await shot('xlsx-visual-088-sticky-table-and-filtered-total');
  await saveDocument();
  const filtered = open(), filteredTable=model(filtered).tables[0];
  assert.deepEqual(filteredTable.filter.columns[0].criteria.values,['6']);
  assert.ok(parsedCell(filtered,'B9').formula.text.includes('SUBTOTAL(103,'));
  assert.equal(parsedCell(filtered,'B9').content.value,1);
  assert.equal(parsedCell(filtered,'E12').content.value,777);
  assert.equal(model(filtered).autoFilter,undefined);
  filtered.close();
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-visual-088-table-filter-and-total-reopened.xlsx'));
  await reopenSavedOffice(file,grid);
  await show('B9','1');
  await show('C9','12');
  await editMode();
  await select('B3');
  await mouseClick(cell('B3')+' button[data-table-filter]');
  await hit('clear the retained native table filter',filter+' button[aria-label="清除筛选"]:not(:disabled)');
  await show('C9','122');
  await select('B9');
  await totalFunction('求和');
  await show('B9','61');
  console.log('XLSX-088: sticky table names and filters route only to their native table, total commands remain separate, history and reopening retain filter and calculation.');
  await select('A5');
  await tableTools();
  await hit('open conversion confirmation',command('转换为区域'));
  await change('remove the table and rewrite its references',() =>
    hit('keep cells and convert','.sheet-table-message .primary-button'));
  await tabState(false);
  await show('B9','61');
  await show('C9','122');
  await show('E11','61');
  await hit('undo conversion to reconstruct the table','button[aria-label="撤销"]:not(:disabled)');
  await select('A5');
  await tabState(true);
  await show('C9','122');
  await show('E11','61');
  await hit('redo conversion with the same logical extent','button[aria-label="重做"]:not(:disabled)');
  await tabState(false);
  await show('B9','61');
  await show('C9','122');
  await show('E11','61');
  await saveDocument();
  const ordinary = open();
  assert.deepEqual(model(ordinary).tables,[]);
  assert.equal(parsedCell(ordinary,'C5').formula.text,"'Supply intake'!$B$5*2");
  assert.equal(parsedCell(ordinary,'E11').formula.text,"SUM('Supply intake'!$B$4:$B$8)");
  assert.equal(parsedCell(ordinary,'E12').content.value,777);
  assert.ok(!Object.hasOwn(unzipSync(readFileSync(path)),table.partPath));
  ordinary.close();
  await reopenSavedOffice(file,grid);
  await show('B3','Count');
  await show('B9','61');
  await show('C9','122');
  await show('E11','61');
  await shot('xlsx-86-converted-and-reopened');
  console.log('XLSX-108: the native table and column suggestions identify their worksheet, insert the structured reference, and preserve it through undo/redo and reopening.');
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-86-converted-native-range.xlsx'));
  source.close();
  passed('XLSX-E180','XLSX-E181','XLSX-E182','XLSX-E183','XLSX-E184','XLSX-E185','XLSX-E186');
}
