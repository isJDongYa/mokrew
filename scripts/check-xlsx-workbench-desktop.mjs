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
import { unzipSync } from 'fflate';

const sample = 'xlsx-46-retention-grid-workbench.xlsx';
const frozen = 'xlsx-06-frozen-panes-merged-grid.xlsx';
const sparse = 'xlsx-02-sparse-grid-last-cell.xlsx';
export const xlsxWorkbenchFixtures = [sample, frozen, sparse];
const grid = '.worksheet-grid:not([hidden])';
const scroller = grid + ' .worksheet-scroll';
const nameBox = '.worksheet-formula:not([hidden]) > input:first-child';
const formula = '.worksheet-formula-editing > .worksheet-formula-input';
const reader = '.document-reading-controls:not([hidden])';
const mode = value => '.document-mode[aria-label=' + JSON.stringify(value) + ']';
const tab = name => '.document-ribbon [data-office-tab=' + JSON.stringify(name) + ']';
const tool = label => '.document-ribbon button[aria-label=' + JSON.stringify(label) + ']';
const menu = label => '[role=menuitem][aria-label=' + JSON.stringify(label) + ']';
const cell = ref => grid + ' td[data-cell=' + JSON.stringify(ref) + ']';
const chart = grid + ' .worksheet-drawing:has(canvas)';
const activeCell = ref => cell(ref) + '.worksheet-active-cell';

export async function checkXlsxWorkbench({openOffice, reopenSavedOffice, saveDocument, activeDocument, evaluate, until, shot,
  hit, click, resize, toggleMax, project, savedChecklistSamples, host, call, pressEnter, mouseClick, valueOf, ui, passed}) {
  const wait = (selector, caption) => until(() => evaluate('Boolean(' + ui(selector) + ')'), caption);
  const frame = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  const value = selector => evaluate(ui(selector) + '?.value');
  const focus = selector => evaluate(ui(selector) + '.focus({preventScroll:true})');
  const text = selector => evaluate(ui(selector) + '?.textContent.trim()');
  const key = async (key, modifiers = 0) => {
    await call('Input.dispatchKeyEvent', { type: 'keyDown', key, modifiers });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', key, modifiers });
  };
  const xy = selector => evaluate(`(() => {
    const element = ${ui(selector)};
    const rect = element.getBoundingClientRect();
    if (!rect.width || !rect.height) throw Error('Empty mouse target: ' + ${JSON.stringify(selector)});
    return {x: rect.x + rect.width/2, y: rect.y + rect.height/2};
  })()`);
  const pointer = async (start, end, modifiers = 0) => {
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...start });
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...start, button: 'left', buttons: 1, clickCount: 1, modifiers });
    for (let step = 1; step <= 4 && (end.x !== start.x || end.y !== start.y); step++) {
      await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: start.x + (end.x - start.x) * step / 4,
        y: start.y + (end.y - start.y) * step / 4, button: 'left', buttons: 1, modifiers });
    }
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...end, button: 'left', clickCount: 1, modifiers });
  };
  async function select(ref, active = ref.split(':')[0]) {
    await until(() => evaluate(`new Promise(resolve => {
      const field = ${ui(nameBox)};
      requestAnimationFrame(() => requestAnimationFrame(() => resolve(field?.isConnected
        && field === ${ui(nameBox)} && field.getBoundingClientRect().width > 0)));
    })`), 'the name box is attached to the active worksheet');
    await pressEnter(nameBox,ref);
    await wait(activeCell(active), 'active cell ' + active + ' in grid').catch(async cause => {
      await shot('xlsx-workbench-selection-failed-' + active);
      const state = await evaluate(`({
        name: ${ui(nameBox)}?.value,
        active: Array.from(document.querySelectorAll('.worksheet-active-cell'), cell => cell.dataset.cell),
        edit: Boolean(${ui(formula)}),
        scrollTop: ${ui(scroller)}?.scrollTop,
      })`);
      throw new Error(cause.message + ' ' + JSON.stringify(state), { cause });
    });
  }
  const header = '.worksheet-column-heads [data-index="2"]';
  await resize(1480,960);
  await openOffice(sample,grid);
  await wait(cell('B2'), 'native value visible from persisted sheet');
  await wait(cell('A1'), 'authored workbook heading loads in the app');
  assert.equal(await evaluate('document.documentElement.dataset.theme'),'dark');
  const headingFill = await evaluate(`getComputedStyle(${ui(cell('A1'))}).backgroundColor`);
  assert.equal(headingFill,'rgb(215, 235, 240)');
  const chartSeries=async()=> {
    const {content}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'});
    const drawings=content.workbook.sheets[0].drawings;
    return drawings.find(item=>item.chart).chart.plots[0].series;
  };
  const visible=await chartSeries();
  assert.deepEqual(visible[0].categories,['Morning','Evening']);
  assert.deepEqual(visible.map(item=>item.values),[[10,30],[20,50]]);
  assert.deepEqual(visible[1].sourceIndices,[0,2]);
  await shot('xlsx-46-authored-color-in-dark-mode');
  passed('XLSX-L-101');
  passed('XLSX-V402');

  const searchOptions = reader + ' button[aria-label="工作表查找选项"]';
  await hit('open worksheet search from the reading toolbar', searchOptions);
  const findForm = '.form-popover';
  await wait(findForm + ' input[aria-label="查找"]', 'worksheet reader shows actual search options');
  await valueOf(findForm + ' input[aria-label="查找"]', 'Pending');
  await hit('search the read-only sheet', findForm + ' button[type=submit]');
  await hit('locate the native search result', menu('Dispatch shifts!B5'));
  await wait(activeCell('B5'), 'the read-only search result selects B5');
  assert.equal(await text(activeCell('B5')), 'Pending');
  passed('XLSX-U001', 'XLSX-R020');

  const readerZoom = reader + ' .zoom-controls:not([hidden]) input[data-zoom]';
  await valueOf(readerZoom, '125%');
  await until(() => evaluate(`getComputedStyle(${ui(grid)}).zoom === '1.25'`), 'reading toolbar changes the painted worksheet scale');
  await shot('xlsx-46-reader-zoom-and-match');
  await valueOf(readerZoom, '100%');
  await until(() => evaluate(`getComputedStyle(${ui(grid)}).zoom === '1'`), 'restore the reader viewport scale');
  passed('XLSX-U004');

  const initialCell = await text(cell('B2'));
  await focus(scroller);
  await key('End',2);
  await wait(activeCell('G64'), 'Control-End reaches actual last used cell inside a stale dimension');
  assert.equal(await text(activeCell('G64')),'7');
  passed('XLSX-R017');
  assert.equal(await evaluate(`(() => {
    const model = ${ui(cell('B2'))}, viewport = ${ui(scroller)};
    return !!model && model.getBoundingClientRect().bottom > viewport.getBoundingClientRect().top;
  })()`), false, 'the original native cell has left the visible region');
  await select('B2');
  assert.equal(await text(activeCell('B2')), initialCell);
  const wheel = await xy(scroller);
  await call('Input.dispatchMouseEvent',{type:'mouseWheel',...wheel,deltaX:0,deltaY:560});
  await until(() => evaluate('!'+ui(cell('B2'))+' && '+ui(scroller)+'.scrollTop > 300'),
    'the wheel moves the active cell outside the virtual window');
  assert.equal(await value(nameBox),'B2');
  assert.equal(await value('.worksheet-formula-input'),'10');
  await focus(scroller);
  await key('ArrowDown');
  await wait(activeCell('B4'),'keyboard navigation brings the next visible row back into the viewport');
  assert.equal(await value(nameBox),'B4');
  await select('B2');
  passed('XLSX-R412');
  const logicalB = await evaluate(`[${ui(header)}.getBoundingClientRect(),${ui(cell('B2'))}.getBoundingClientRect()].map(rect => [rect.left,rect.width])`);
  assert.ok(Math.abs(logicalB[0][0]-logicalB[1][0])<2 && Math.abs(logicalB[0][1]-logicalB[1][1])<2,
    'native B2 aligns to the visible B heading without a phantom header column');
  for (const [command, property] of [['突出当前行','highlight-row'], ['突出当前列','highlight-column'], ['护眼配色','eye-comfort']]) {
    await hit('open worksheet display options', '.worksheet-display');
    await hit(command, menu(command));
    assert.equal(await evaluate(`${ui(grid)}.hasAttribute(${JSON.stringify('data-'+property)})`),true);
  }
  for(const ref of ['B4','C2']){
    assert.equal(await evaluate('getComputedStyle('+ui(cell(ref))+').backgroundColor'),'rgb(252, 242, 224)');
  }
  assert.ok(await evaluate(ui(header)+'.hasAttribute("data-active-heading")'));
  assert.notEqual(await evaluate('getComputedStyle('+ui(header)+').backgroundColor'),
    await evaluate('getComputedStyle('+ui('.worksheet-column-heads [data-index="3"]')+').backgroundColor'));
  assert.equal(await evaluate('getComputedStyle('+ui(grid)+').backgroundColor'),'rgb(204, 232, 207)');
  passed('XLSX-R013','XLSX-R014','XLSX-R019');

  const headers = await evaluate(`${ui(cell('B2'))}.headers.split(' ').map(id => {
    const title = document.getElementById(id);
    return [title.scope, title.textContent];
  })`);
  assert.deepEqual(headers,[['row','2'],['col','B']]);
  const { nodes } = await call('Accessibility.getFullAXTree',{});
  assert.ok(nodes.some(node=>node.role?.value === 'rowheader' && node.name?.value === '2'));
  assert.ok(nodes.some(node=>node.role?.value === 'columnheader' && node.name?.value === 'B'));
  passed('XLSX-R027');

  const number = prefix => evaluate(ui('[data-summary=' + prefix + ']') + '?.dataset.value');
  await select('B2:C4');
  await until(async()=>await number('count')==='4','default visible count');
  if(await number('numeric')===undefined){
    await evaluate("document.querySelector('.worksheet-summary').dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,clientX:700,clientY:500}))");
    await hit('enable number count','[role^=menuitem][aria-label="数值计数"][aria-checked="false"]');
  }
  await until(async()=>await number('numeric')==='4' && await number('count')==='4' && await number('sum')==='110',
    'hidden rows are excluded by default');
  assert.equal(await number('average'),'27.5');
  await shot('xlsx-L038-visible-summary');
  await select('B2:C5');
  await until(async()=>await number('count')==='5' && await number('sum')==='110','Pending only adds to nonblank count');
  await evaluate("document.querySelector('.worksheet-summary').dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,clientX:700,clientY:500}))");
  await hit('include hidden rows in the same selection','[role^=menuitem][aria-label="只统计可见单元格"]');
  await until(async () => await number('count') === '7' && await number('sum') === '230', 'selection stats read the complete native range');
  assert.ok(Math.abs(Number(await number('average')) - 230/6) < 1e-9);
  passed('XLSX-R028','XLSX-L-038');
  await select('B2:C5');
  const clipboardMatch = expected => until(() => evaluate('navigator.clipboard.readText().then(value => value === ' + JSON.stringify(expected) + ')'),
    'clipboard contains physically selected workbook data');
  await key('c',2);
  await clipboardMatch('10\t20\n30\t50\nPending\t');
  passed('XLSX-R025');
  await hit('open row-preserving clipboard choice','.worksheet-display');
  await hit('copy including hidden rows',menu('复制并包含隐藏行列'));
  await clipboardMatch('10\t20\n40\t80\n30\t50\nPending\t');
  passed('XLSX-R026');

  await mouseClick('.worksheet-fullscreen');
  await until(() => evaluate(`document.fullscreenElement === ${ui(grid)}.closest('.worksheet')
    && document.fullscreenElement.contains(${ui(grid)}) && ${ui(grid)}?.getClientRects().length > 0
    && ${ui('.worksheet-fullscreen')}.getAttribute('aria-pressed') === 'true'
    && ${ui('.worksheet > .worksheet-exit-fullscreen')}.getClientRects().length > 0`),
    'the document enters native fullscreen with the worksheet and its exit button visible');
  await shot('xlsx-46-workbench-fullscreen');
  await mouseClick('.worksheet > .worksheet-exit-fullscreen');
  await until(() => evaluate(`document.fullscreenElement === null
    && ${ui('.worksheet-fullscreen')}.getAttribute('aria-pressed') === 'false'
    && !${ui('.worksheet > .worksheet-exit-fullscreen')}.getClientRects().length`), 'fullscreen grid exits to the workbench');
  passed('XLSX-E034');

  await select('D62');
  const readScroll = await evaluate(ui(scroller) + '.scrollTop');
  assert.ok(readScroll > 200);
  await hit('enter native workbook edit mode',mode('编辑'));
  await wait(formula,'editing formula bar');
  await wait(activeCell('D62'),'editing retains the preview selection');
  assert.ok(Math.abs(await evaluate(ui(scroller) + '.scrollTop') - readScroll) < 2);
  await select('B2:C4');
  await until(async()=>await number('sum')==='230'||await number('sum')==='110','summary restored on entering edit mode');
  const setVisible=async()=>{
    await evaluate("document.querySelector('.worksheet-summary').dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,clientX:700,clientY:500}))");
    await hit('toggle summary scope','[role^=menuitem][aria-label="只统计可见单元格"]');
  };
  const wasFull=await number('sum')==='230';
  if (wasFull) await setVisible();
  await select('B2');
  await key('ArrowRight',8);
  await key('ArrowDown',8);
  await wait(activeCell('B2'),'extend while retaining B2');
  await frame();
  assert.equal(await value(nameBox),'B2:C4');
  for (const [action,modifiers,ref] of [['Tab',0,'C2'],['Tab',0,'B4'],['Enter',0,'C2'],['Tab',8,'B2']]) {
    await key(action,modifiers);
    await frame();
    assert.equal(await value(nameBox),ref,action+' in B2:C4 expected '+ref+' after '+modifiers);
    await wait(activeCell(ref),'active in B2:C4 '+ref);
    await until(async()=>await number('count')==='4' && await number('sum')==='110','range still spans both visible rows');
  }
  await shot('xlsx-L039-wrap');
  passed('XLSX-L-039');
  if (wasFull) await setVisible();
  await select('B4');
  await pressEnter(formula,'34');
  await until(async () => await text(cell('B4')) === '34', 'editing native B4 updates the grid');
  await wait('.sheet-dirty-status:not([hidden])','status bar reports the unsaved workbook');
  passed('XLSX-E011');
  const undo = '.office-quick-actions button[aria-label="撤销"]';
  const redo = '.office-quick-actions button[aria-label="重做"]';
  async function historyState(canUndo, canRedo) {
    await until(async () => {
      const { canUndo: undoable, canRedo: redoable } = await host.runtime.dispatch('document.status', { id: await activeDocument() });
      return undoable === canUndo && redoable === canRedo
        && await evaluate(ui(undo) + '.disabled') === !canUndo && await evaluate(ui(redo) + '.disabled') === !canRedo;
    }, 'undo and redo actions track the current AST transaction history');
  }
  await historyState(true, false);
  await hit('undo the first edit from the workbench', undo + ':not(:disabled)');
  await until(async () => await text(cell('B4')) === '30', 'undo restores the native B4 value');
  await historyState(false, true);
  await hit('redo the native edit from the workbench', redo + ':not(:disabled)');
  await until(async () => await text(cell('B4')) === '34', 'redo restores the committed B4 value');
  await historyState(true, false);
  await select('B4');
  passed('XLSX-U010');

  await frame();
  const selectedScroll = await evaluate(ui(scroller) + '.scrollTop');
  await hit('return to workbook preview',mode('只读'));
  await wait(activeCell('B4'),'preview retains the latest active cell from editing');
  await frame();
  assert.equal(await value(nameBox),'B4');
  const restoredScroll = await evaluate(ui(scroller) + '.scrollTop');
  assert.ok(Math.abs(restoredScroll - selectedScroll) < 2, 'expected scroll ' + selectedScroll + ', restored ' + restoredScroll);
  passed('XLSX-E002');
  await select('B4');
  assert.equal(await text(cell('B4')),'34');
  passed('XLSX-E028');
  await hit('return to workbook editing',mode('编辑'));
  await wait('.worksheet-formula-editing ' + '+ ' + grid, 'editing mode has its own selection');
  await wait(activeCell('B4'),'edit mode restores its active cell');
  assert.equal(await value(nameBox),'B4');
  passed('XLSX-E003','XLSX-U012');

  await select('B2:C5');
  await until(async () => await number('count') === '7' && await number('sum') === '234', 'status bar recalculates after edited B4');
  assert.equal(await number('average'),'39');
  passed('XLSX-E038','XLSX-E039','XLSX-E040');
  const zoom = '.sheet-status-tools input[data-zoom]';
  await valueOf(zoom,'125%');
  await until(() => evaluate(`getComputedStyle(${ui(grid)}).zoom === '1.25'`), 'footer zoom changes the grid surface');
  await valueOf(zoom,'100%');
  passed('XLSX-E041');

  await pointer(await xy(cell('B2')),await xy(cell('C4')));
  assert.equal(await value(nameBox),'B2:C4');
  assert.equal(await evaluate(`${ui(cell('B4'))}.getAttribute('aria-selected')`),'true');
  passed('XLSX-E044');
  await pointer(await xy(cell('B6')),await xy(cell('C6')),4);
  assert.equal(await value(nameBox),'B6');
  assert.equal(await evaluate(`${ui(nameBox)}.getAttribute('aria-description')`),'B2:C4,B6:C6');
  assert.equal(await evaluate(`${ui(cell('B4'))}.getAttribute('aria-selected')`),'true');
  assert.equal(await evaluate(`${ui(cell('C6'))}.getAttribute('aria-selected')`),'true');
  assert.equal(await evaluate(`${ui(cell('B5'))}.hasAttribute('aria-selected')`),false);
  await until(() => evaluate(`${ui('[data-summary=sum]')}?.dataset.value === '264'`), 'disjoint ranges are summarized once together');
  passed('XLSX-E045');

  await select('B4');
  await hit('open the native number formatting tool',tool('自定义格式'));
  const format = '.form-popover input[aria-label="格式代码"]';
  await wait(format,'native number format dialogue opens');
  await evaluate(`(() => { const field = ${ui(format)}; field.value = '0.00'; field.dispatchEvent(new Event('input',{bubbles:true})); })()`);
  await until(async () => (await text('.sheet-format-preview')) === '34.00','format dialogue previews the actual selected value');
  await hit('apply native cell format','.form-popover button[type=submit]');
  await until(async () => await text(cell('B4')) === '34.00','native edited format paints the sheet');

  await hit('select native Data ribbon tab',tab('data'));
  await wait(tool('排序'),'Data tab exposes native sorting actions');
  assert.equal(await evaluate(ui(tab('data')) + '.getAttribute("aria-selected")'),'true');
  await frame();
  await mouseClick(await ribbonControl('其他筛选方式','按所选区域排序'));
  const scope = menu('仅排序 B4');
  await reachable(scope,'a single-cell selection offers the original B4 scope');
  await shot('xlsx-46-wide-sort-scope');
  await mouseClick(scope);
  const sortRange = '.form-popover input[aria-label="区域"]';
  await wait(sortRange,'wide Dock can invoke the native sort control directly');
  assert.equal(await value(sortRange),'B4');
  await key('Escape');
  await until(() => evaluate('!' + ui('.form-popover')), 'dismiss the sort form on the wide Dock');
  await mouseClick(cell('C4'));
  await wait(activeCell('C4'),'wide Dock still supports direct pointer selection on the grid');
  assert.equal(await text(activeCell('C4')),'50');
  await shot('xlsx-46-wide-ribbon-and-grid');
  passed('XLSX-E005','XLSX-V400');
  await hit('select worksheet Tools tab',tab('tools'));
  await wait(tool('属性窗格'),'worksheet tools include properties');
  await evaluate(ui(tool('属性窗格')) + '.dispatchEvent(new MouseEvent("contextmenu",{bubbles:true,cancelable:true}))');
  await hit('pin worksheet properties to Quick Access toolbar',menu('固定到快捷工具栏'));
  const pin = '.office-pinned-actions button[aria-label="属性窗格"]';
  await hit('use pinned worksheet properties',pin);
  await wait('.office-properties:not([hidden])','pinned action opens workbook properties');
  await click(pin);
  await until(() => evaluate('!' + ui('.office-properties:not([hidden])')), 'worksheet properties closes');
  passed('XLSX-E004');

  await hit('command search in workbook ribbon',tool('查找命令'));
  const command = '.office-command-search input[type=search]';
  await evaluate(`(() => {
    const input = ${ui(command)};
    input.value = '属性窗格';
    input.dispatchEvent(new Event('input',{bubbles:true}));
  })()`);
  await pressEnter(command,'属性窗格');
  await wait('.office-properties:not([hidden])','command search actually opens the worksheet properties panel');
  passed('XLSX-E013');

  for (const id of ['drawing','chartText','chartDesign']) {
    assert.equal(await evaluate('Boolean(' + ui(tab(id)) + ')'), false, 'a cell selection has no chart ribbon');
  }
  await mouseClick(chart);
  await until(() => evaluate(`${ui(tab('chartDesign'))}?.getAttribute('aria-selected') === 'true' && ${ui(chart)}?.classList.contains('office-active-object')`),
    'chart selection brings native chart ribbon to the foreground');
  passed('XLSX-E006','XLSX-U011');
  await hit('open data for the selected chart',tool('选择数据'));
  const sourceDialog='.sheet-chart-options[role="dialog"]';
  await wait(sourceDialog,'the chart tools open chart data');
  assert.equal(await evaluate(ui(sourceDialog+' input[aria-label="图表数据区域"]')+'.value'),"='Dispatch shifts'!$A$2:$C$4");
  await wait(sourceDialog+' input[aria-label="Water intake"]','source lists the original first series');
  await wait(sourceDialog+' input[aria-label="Return flow"]','source lists the second series');
  await mouseClick(sourceDialog+' input[aria-label="Evening"]');
  await shot('xlsx-L103-source');
  await mouseClick(sourceDialog+' button[aria-label="取消"]');
  assert.deepEqual((await chartSeries())[0].categories,['Morning','Evening']);
  passed('XLSX-L-103','XLSX-L-107');
  const showHidden=async()=>{
    await hit('open drawing tools for the selected chart',tab('drawing'));
    await hit('toggle hidden data on selected chart',tool('显示隐藏数据'));
  };
  await showHidden();
  await until(async()=> (await chartSeries())[0].categories.length===3,'include the hidden data on the chart');
  assert.deepEqual((await chartSeries()).map(item=>item.values),[[10,40,34],[20,80,50]]);
  await shot('xlsx-L102-include-hidden');
  await mouseClick(chart);
  await showHidden();
  await until(async()=> (await chartSeries())[0].categories.length===2,'exclude the hidden record again');
  await frame();
  await wait(chart,'chart reappears after hidden-data edit');
  if (!await evaluate(ui(chart)+'.classList.contains("office-active-object")')) await mouseClick(chart);
  await wait(chart+'.office-active-object','selected chart retained after display changes');
  passed('XLSX-L-102','XLSX-L-106');
  const initialWidth = await evaluate(ui('.office-center') + '.clientWidth');
  const grip = await xy('.office-pane-grip:not([hidden])');
  await pointer(grip,{x:grip.x-80,y:grip.y});
  await until(() => evaluate(ui('.office-center') + '.clientWidth < ' + (initialWidth - 60)), 'dragged properties pane leaves less sheet canvas');
  await hit('close the properties pane','.office-properties:not([hidden]) .office-side-title button');
  assert.equal(await evaluate(ui(chart) + '.classList.contains("office-active-object")'),true);
  passed('XLSX-E009','XLSX-E010');

  const save = '.office-quick-actions button[aria-label="保存"]';
  await call('Input.dispatchMouseEvent',{type:'mouseMoved', ...await xy(save)});
  await until(() => evaluate(`/⌘S|Ctrl\\+S/u.test(${ui('[role=tooltip]')}?.innerText || '')`),'save tooltip includes the native keyboard shortcut');
  passed('XLSX-E012');
  await hit('return to native View tab',tab('view'));
  await focus(tab('view'));
  await key('ArrowLeft');
  assert.ok(await evaluate('document.activeElement.matches(".document-ribbon [role=tab]:not([data-office-tab=view])")'));
  await key('Tab');
  assert.ok(await evaluate('document.activeElement.closest(".document-ribbon") && document.activeElement.matches(":is(button, input,select):not(:disabled)")'));
  passed('XLSX-E014');

  await select('D62');
  const editScroll = await evaluate(ui(scroller) + '.scrollTop');
  await hit('collapse workbook ribbon',tool('折叠功能区'));
  await frame();
  assert.equal(await evaluate(ui(scroller) + '.scrollTop'),editScroll);
  assert.equal(await value(nameBox),'D62');
  await hit('expand workbook ribbon',tool('展开功能区'));
  passed('XLSX-E008');

  await hit('activate Home on a narrow workbook Dock',tab('home'));
  await resize(430,880);
  await frame();
  const narrowFind = '.office-group-popup button[data-office-command-id="Find"]:not(:disabled)';
  const ribbonLayout = `(() => ({
    width: innerWidth,
    tab: document.querySelector('.document-ribbon [aria-selected=true]')?.getAttribute('data-office-tab'),
    overflow: document.querySelector('.office-group-overflow')?.getAttribute('aria-expanded'),
    groups: Array.from(document.querySelectorAll('.office-group-slot'), group =>
      [group.dataset.officeGroup, group.querySelector('button.office-group-trigger')?.getAttribute('aria-label')]),
    popup: Array.from(document.querySelectorAll('.office-group-popup button'), button => button.getAttribute('aria-label')),
  }))()`;
  try {
    await hit('expose a temporarily folded Home tab',tab('home'));
    await hit('narrow workbook ribbon exposes group overflow','.document-ribbon .office-group-overflow:not([hidden])');
    await hit('open the omitted data commands',menu('数据操作'));
    await hit('open Find from the narrow overflow menu',narrowFind);
    await hit('execute Find from the menu',menu('查找'));
  } catch (cause) {
    await shot('xlsx-46-narrow-ribbon-action-state');
    throw new Error('Narrow XLSX ribbon state ' + JSON.stringify(await evaluate(ribbonLayout)), { cause });
  }
  const find = '.sheet-find-dialog[open]';
  await wait(find,'narrow Dock executes the Find command');
  await evaluate(`(() => {
    const field = ${ui(find + ' input[type=search]')};
    field.value = 'Pending';
    field.dispatchEvent(new Event('input',{bubbles:true}));
  })()`);
  await hit('run the native worksheet search',find + ' button[aria-label="查找全部"]');
  await wait(find + ' [data-sheet-find-cell="B5"]','the narrow overflow Find actually reads a native cell');
  await shot('xlsx-46-narrow-overflow-executed');
  await mouseClick(find+' button[aria-label="关闭"]');
  await until(()=>evaluate('!'+ui(find)),'the independent Find panel has closed');
  await resize(1280,900);
  await toggleMax(false);
  const editorDock = '.dock[data-window="editor"]';
  const editorWidth = () => evaluate(ui(editorDock)+'?.clientWidth');
  await until(()=>evaluate('innerWidth===1280 && document.querySelectorAll(".dock").length>1'),'the real 1280-pixel multi-Dock layout');
  const splitter = async () => evaluate(`(() => {
    const left = ${ui(editorDock)}.getBoundingClientRect().left;
    const boundary = [...document.querySelectorAll('.dock .handle.right')].find(node=>{
      const rect=node.getBoundingClientRect();
      return Math.abs((rect.left+rect.right)/2-left)<2;
    });
    if (!boundary) throw Error('The editor Dock has no adjacent split handle');
    const box=boundary.getBoundingClientRect(),y=box.top+box.height/2;
    const x=[box.left+1.5,box.left+box.width/2,box.right-1.5].find(x=>boundary.contains(document.elementFromPoint(x,y)));
    if (x===undefined) throw Error('The editor split handle is covered at the tested point');
    return {x,y};
  })()`);
  const width = await editorWidth();
  if (Math.abs(width-416)>12) {
    const start = await splitter();
    await pointer(start,{x:start.x+width-416,y:start.y});
  }
  await until(async()=>Math.abs((await editorWidth())-416)<=12,'workbook editor measures approximately 416 pixels at 1280');
  await select('B4');
  await until(async()=>await text(cell('B4'))==='34.00' && await value(formula)==='34','the narrow editor has rendered the selected value');
  await frame();
  function reachable(selector,caption) {
    return until(()=>evaluate(`(() => {
    const node = ${ui(selector)};
    if (!node) return false;
    const rect=node.getBoundingClientRect();
    return node.contains(document.elementFromPoint(rect.x+rect.width/2,rect.y+rect.height/2));
  })()`),caption+' has a reachable pointer target');
  }
  async function ribbonControl(group,caption,node='button') {
    const frame = '[role=group][aria-label='+JSON.stringify(group)+']';
    const control = frame+' '+node+'[aria-label='+JSON.stringify(caption)+']:not(:disabled)';
    const mode = await evaluate(ui('.document-ribbon '+frame)+'?.closest(".office-group-slot")?.dataset.officeGroup');
    if (mode==='hidden') {
      await mouseClick('.document-ribbon .office-group-overflow:not([hidden])');
      try { await reachable(menu(group),'overflow group '+group) }
      catch (error) {
        await shot('xlsx-visual-ui-014-narrow-overflow-obscured');
        throw new Error(error.message+' · '+await evaluate(`JSON.stringify(
          [...document.querySelectorAll('#overlays .menu button')].map(node=>{
            const box=node.getBoundingClientRect();
            const hit=document.elementFromPoint(box.x+box.width/2,box.y+box.height/2);
            return {label:node.getAttribute('aria-label'),box:box.toJSON(),hit:hit?.className};
          }))`),{cause:error});
      }
      await mouseClick(menu(group));
    } else if (mode==='compact') {
      // The compact title can differ from the full group's accessible name.
      const trigger = '.document-ribbon .office-group-slot[data-office-group="compact"]:has(> '+frame+') > button.office-group-trigger';
      await reachable(trigger,'collapsed group '+group);
      await mouseClick(trigger);
    }
    await reachable(control,'ribbon command '+caption);
    return control;
  }
  await mouseClick(await ribbonControl('剪贴板','选择性粘贴'));
  await reachable(menu('复制活动格'),'copy active cell from clipboard menu');
  await mouseClick(menu('复制活动格'));
  try { await clipboardMatch('34') }
  catch (error) { throw new Error(error.message+' · '+JSON.stringify({
    narrowClipboard:await evaluate('navigator.clipboard.readText().catch(String)'),
    address:await value(nameBox), value:await value(formula), notice:await text('#notice'),
  }),{cause:error}) }
  await key('Escape');
  await mouseClick(await ribbonControl('数字与样式','自定义格式'));
  await wait(format,'custom format opens from the narrow Dock');
  assert.equal(await value(format),'0.00');
  await key('Escape');
  await mouseClick(await ribbonControl('字体','字体','button.sheet-format-picker'));
  await wait('.sheet-format-list input[role="combobox"]','font search opens from the narrow Dock');
  await key('Escape');
  await until(()=>evaluate('!document.querySelector(".sheet-format-list")'),'Escape cancels the font search');
  if (await evaluate('Boolean(document.querySelector(".office-group-popup"))')) await key('Escape');
  await ribbonControl('对齐','居中');
  await key('Escape');
  assert.equal(await value(nameBox),'B4');
  await shot('xlsx-visual-ui-014-editor-dock-416');
  await select('B4');
  await call('Input.insertText',{text:'='});
  await until(async()=>await value(formula)==='=','the narrow Dock supports starting a formula in the grid');
  await mouseClick('.worksheet-tab[aria-label="Audited shifts"]');
  await wait('.worksheet-tab[aria-label="Audited shifts"][aria-selected="true"]','the worksheet tab changes while retaining the source formula');
  await wait(cell('B4'),'the reference sheet is ready');
  await mouseClick(cell('B4'));
  await until(async()=>(await value(formula))?.includes('Audited shifts') && (await value(formula))?.includes('B4'),
    'the narrow Dock supports worksheet-tab navigation and formula pointing');
  const narrowReference = await value(formula);
  const narrowRevision = (await host.runtime.dispatch('document.status',{id:await activeDocument()})).revision;
  const edge = await splitter();
  await pointer(edge,{x:edge.x-35,y:edge.y});
  assert.equal(await value(formula),narrowReference);
  assert.equal((await host.runtime.dispatch('document.status',{id:await activeDocument()})).revision,narrowRevision);
  await toggleMax(true);
  await until(()=>evaluate('document.querySelectorAll(".dock").length===1'),'the editor Dock is maximized again');
  assert.equal(await value(formula),narrowReference);
  await until(()=>evaluate('document.activeElement === '+ui(formula)),'the maximized Dock returns focus to the source formula draft');
  for (let press=0;press<2;press++) {
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  }
  await until(()=>evaluate(ui(grid)+'?.dataset.entryMode === "ready"'),'cancel returns to the original source workbook cell');
  await resize(1480,960);
  await frame();
  passed('XLSX-E007','XLSX-V401');

  await select('C4');
  await hit('select worksheet view commands',tab('view'));
  await hit('apply native worksheet split view',tool('拆分窗口'));
  const splits = grid + ' .worksheet-pane';
  await until(() => evaluate(`document.querySelectorAll(${JSON.stringify(splits)}).length === 4`),'native worksheet split presents four independent scroll frames');
  await shot('xlsx-46-full-workbench-native-split');
  await saveDocument();
  await wait('.sheet-dirty-status[hidden]','status bar clears after save');
  const path = join(project,sample);
  const saved = unzipSync(readFileSync(path));
  const worksheet = Buffer.from(saved['xl/worksheets/sheet1.xml']).toString();
  assert.match(worksheet,/<(?:\w+:)?pane [^>]*state="split"/u);
  assert.match(worksheet,/<(?:\w+:)?row[^>]+\br="3"[^>]+hidden="1"/u);
  await reopenSavedOffice(sample,grid);
  await until(() => evaluate(`document.querySelectorAll(${JSON.stringify(splits)}).length === 4`),'persisted worksheet split is loaded in a fresh read session');
  await select('B4');
  assert.equal(await text(activeCell('B4')),'34.00');
  const snapshot = await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'});
  assert.equal(snapshot.content.workbook.sheets[0].view.pane.state,'split');
  const topPane = splits + '[data-pane="topLeft"] .worksheet-scroll';
  const bottomPane = splits + '[data-pane="bottomLeft"] .worksheet-scroll';
  const paneScroll = selector => evaluate(ui(selector) + '.scrollTop');
  const topStart = await paneScroll(topPane);
  const bottomStart = await paneScroll(bottomPane);
  await evaluate(ui(bottomPane) + '.scrollBy(0, 260)');
  await until(async () => await paneScroll(bottomPane) > bottomStart + 200,
    'the lower split pane scrolls on its own');
  assert.equal(await paneScroll(topPane), topStart);
  await shot('xlsx-46-reopened-split-independent-scroll');
  passed('XLSX-R007');
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx46-grid-workbench-reopened.xlsx'));
  await shot('xlsx-46-saved-grid-workbench-reopened');
  passed('XLSX-E037');

  await resize(1430, 660);
  await toggleMax(false);
  await openOffice(frozen, grid + ' .worksheet-window[data-fixed-rows][data-fixed-columns]');
  await hit('edit the workbook with frozen cell headers', mode('编辑'));
  await wait(formula, 'the frozen worksheet has mounted its editing formula bar');
  await select('C32');
  await until(() => evaluate(ui(scroller) + '.scrollTop > 100'), 'the editable body scrolls under the frozen headers');
  const point = await xy(cell('B3'));
  assert.equal(await evaluate(`document.elementFromPoint(${point.x}, ${point.y})?.closest('td')?.dataset.cell`), 'B3');
  await pointer(point, point);
  await wait(activeCell('B3'), 'the actual frozen cell position selects B3');
  assert.equal(await value(nameBox), 'B3');
  assert.equal(await text(activeCell('B3')), 'Sensor');
  assert.ok(await evaluate(ui(scroller) + '.scrollTop > 100'), 'the frozen hit does not reset the body scroll');
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'right', buttons: 2, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'right', clickCount: 1 });
  await hit('capture the frozen cell as a native selection', menu('添加到会话'));
  const id = await activeDocument();
  const found = await until(async () => {
    for (const record of await host.runtime.dispatch('workbench.list')) {
      const reference = record.kind === 'composer' && record.value.references?.find(item => item.documentId === id);
      if (reference) return { record, reference };
    }
  }, 'the actual frozen cell has an AST anchor in the composer draft');
  const { record, reference } = found;
  assert.equal(reference.anchor.format, 'xlsx');
  assert.equal(reference.anchor.sheet, 'workbook:sheet:1');
  assert.equal(reference.anchor.ranges.length, 1);
  assert.match(reference.anchor.ranges[0], /^B3(?::B3)?$/u);
  const selected = await host.runtime.dispatch('document.preview', { id, view: 'xlsx-agent-ast',
    selector: { scope: 'range', sheetId: reference.anchor.sheet, range: reference.anchor.ranges[0] } });
  assert.equal(selected.document.revision, reference.revision);
  assert.deepEqual(selected.content.xlsx.items.map(item => [item.id, item.value]), [['workbook:sheet:1:cell:B3', 'Sensor']]);
  await shot('xlsx-06-frozen-geometric-hit-native-anchor');
  await host.runtime.dispatch('workbench.save', { kind: record.kind, slot: record.slot, workspace: record.workspaceId,
    session: record.sessionId, value: { ...record.value, references: record.value.references.filter(item => item !== reference) } });
  passed('XLSX-R404', 'XLSX-R416');

  await toggleMax(false);
  await openOffice(sparse, grid);
  if (await evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')')) {
    await hit('enter the reader for sparse viewport measurements', mode('只读'));
    await wait(reader, 'the sparse native workbook is in read-only mode');
  }
  const far = 'XFD1048576';
  const headingWidth = () => evaluate(ui(grid+' .worksheet-row-heads')+'.getBoundingClientRect().width');
  await wait(grid+' .worksheet-row-heads span','the first row headings are present');
  const earlyHeading = await headingWidth();
  assert.equal(await evaluate('Boolean(' + ui(cell(far)) + ')'), false);
  await evaluate(`(() => {
    const viewport = ${ui(scroller)};
    viewport.scrollTo(viewport.scrollWidth, viewport.scrollHeight);
  })()`);
  await until(async () => (await text(cell(far)))?.includes('SPARSE END'), 'scrolling reaches the last sparse cell');
  await shot('xlsx-02-scrolled-to-sparse-end');
  await select(far);
  await until(async () => (await text(activeCell(far)))?.includes('SPARSE END'), 'the last legal cell paints from the sparse AST');
  const farDocument = await activeDocument();
  const { content } = await host.runtime.dispatch('document.preview', { id: farDocument, view: 'xlsx-agent-ast',
    selector: { scope: 'cell', sheetId: 'workbook:sheet:1', cell: far } });
  assert.equal(await text(activeCell(far)), content.xlsx.cell.value);
  const painted = await evaluate('document.querySelectorAll(' + JSON.stringify(grid + ' td[data-cell]') + ').length');
  assert.ok(painted > 0 && painted < 4000, 'the visible sparse sheet mounts a bounded set of cells');
  async function checkLastHeadings() {
    const geometry = await evaluate(`(() => {
      const row = ${ui(grid + ' .worksheet-row-heads [data-index="1048576"]')};
      const column = ${ui(grid + ' .worksheet-column-heads [data-index="16384"]')};
      const cell = ${ui(activeCell(far))}.getBoundingClientRect();
      const scroll = ${ui(scroller)}.getBoundingClientRect();
      const text = document.createRange();
      text.selectNodeContents(row.firstChild);
      const digits = text.getBoundingClientRect();
      const heading = row.closest('.worksheet-row-heads').getBoundingClientRect();
      return {
        row: row.textContent,
        column: column.textContent,
        leftSpace: digits.left - heading.left,
        rightSpace: heading.right - digits.right,
        rowOffset: row.getBoundingClientRect().top - cell.top,
        columnOffset: column.getBoundingClientRect().left - cell.left,
        x:cell.x, headerX:column.getBoundingClientRect().x, rowWidth:heading.width,
        scrollLeft:${ui(scroller)}.scrollLeft, scrollWidth:${ui(scroller)}.scrollWidth,
        table:${ui(activeCell(far))}.closest('table').style.cssText, columnStyle:column.style.cssText,
        insideViewport: digits.top >= scroll.top && digits.bottom <= scroll.bottom,
      };
    })()`);
    console.log('XLSX-L-037',JSON.stringify(geometry));
    assert.equal(geometry.row, '1048576');
    assert.equal(geometry.column, 'XFD');
    assert.ok(geometry.leftSpace >= 1 && geometry.rightSpace >= 1 && geometry.insideViewport,
      'all seven digits are visible inside the row header: ' + JSON.stringify(geometry));
    assert.ok(Math.abs(geometry.rowOffset) < 2 && Math.abs(geometry.columnOffset) < 2,
      'the last headings remain aligned with their native cell: ' + JSON.stringify(geometry));
  }
  const readFormula = '.worksheet-formula:not([hidden]) > .worksheet-formula-input';
  assert.equal(await evaluate(ui(readFormula) + '.readOnly'), true);
  assert.equal(await value(readFormula), content.xlsx.cell.value);
  await shot('xlsx-02-sparse-last-cell-actual-window');
  await checkLastHeadings();
  assert.ok(await headingWidth() > earlyHeading, 'the row heading widens for seven digits');
  await select('A1');
  await until(() => evaluate('!' + ui(cell(far))), 'the far sparse cell unmounts on return to the first row');
  await until(async () => await headingWidth() === earlyHeading,'the first row heading restores its usual width');
  passed('XLSX-R003', 'XLSX-R008', 'XLSX-R082', 'XLSX-R411');

  await hit('edit at the sparse workbook edge', mode('编辑'));
  await select(far);
  const changed = 'SPARSE END / verified row header';
  await pressEnter(formula, changed);
  await until(async () => await text(activeCell(far)) === changed, 'the last legal cell paints its native AST edit');
  await saveDocument();
  await reopenSavedOffice(sparse, grid);
  await select(far);
  await until(async () => await text(activeCell(far)) === changed, 'the last legal cell paints the saved AST value');
  const reopened = await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'xlsx-agent-ast',
    selector: { scope: 'cell', sheetId: 'workbook:sheet:1', cell: far } });
  assert.equal(reopened.content.xlsx.cell.value, changed);
  await checkLastHeadings();
  if (savedChecklistSamples) copyFileSync(join(project, sparse), join(savedChecklistSamples, 'xlsx02-sparse-headings-reopened.xlsx'));
  await shot('xlsx-02-reopened-last-row-and-column-headings');
  passed('XLSX-R009');
}
