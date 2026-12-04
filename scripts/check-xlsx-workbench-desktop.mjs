import assert from 'node:assert/strict';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const sample = 'xlsx-46-retention-grid-workbench.xlsx';
export const xlsxWorkbenchFixtures = [sample];
const grid = '.worksheet-grid:not([hidden])';
const scroller = grid + ' .worksheet-scroll';
const nameBox = '.worksheet-formula:not([hidden]) > input:first-child';
const formula = '.worksheet-formula-editing > input:last-child';
const mode = value => '.document-mode[aria-label=' + JSON.stringify(value) + ']';
const tab = name => '.document-ribbon [data-office-tab=' + JSON.stringify(name) + ']';
const tool = label => '.document-ribbon button[aria-label=' + JSON.stringify(label) + ']';
const menu = label => '[role=menuitem][aria-label=' + JSON.stringify(label) + ']';
const cell = ref => grid + ' td[data-cell=' + JSON.stringify(ref) + ']';
const chart = grid + ' .worksheet-drawing:has(canvas)';
const activeCell = ref => cell(ref) + '.worksheet-active-cell';

export async function checkXlsxWorkbench({openOffice, reopenSavedOffice, saveDocument, activeDocument, evaluate, until, shot,
  hit, click, resize, project, savedChecklistSamples, host, call, pressEnter, mouseClick, valueOf, ui, passed}) {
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
  async function select(ref, active = ref.split(':').at(-1)) {
    await pressEnter(nameBox,ref);
    await wait(activeCell(active), 'active cell ' + active + ' in grid');
  }
  const header = '.worksheet-column-heads [data-index="2"]';
  await resize(1480,960);
  await openOffice(sample,grid);
  await wait(cell('B2'), 'native value visible from persisted sheet');
  await wait(cell('A1'), 'authored workbook heading loads in the app');
  assert.equal(await evaluate('document.documentElement.dataset.theme'),'dark');
  const headingFill = await evaluate(`getComputedStyle(${ui(cell('A1'))}).backgroundColor`);
  assert.equal(headingFill,'rgb(215, 235, 240)');
  await shot('xlsx-46-authored-color-in-dark-mode');
  passed('XLSX-V402');
  await focus(scroller);
  await key('End',2);
  await wait(activeCell('G64'), 'Control-End reaches actual last used cell inside a stale dimension');
  assert.equal(await text(activeCell('G64')),'7');
  passed('XLSX-R017');

  await select('B2');
  const logicalB = await evaluate(`[${ui(header)}.getBoundingClientRect(),${ui(cell('B2'))}.getBoundingClientRect()].map(rect => [rect.left,rect.width])`);
  assert.ok(Math.abs(logicalB[0][0]-logicalB[1][0])<2 && Math.abs(logicalB[0][1]-logicalB[1][1])<2,
    'native B2 aligns to the visible B heading without a phantom header column');
  for (const [command, property] of [['突出当前行','highlight-row'], ['突出当前列','highlight-column'], ['护眼配色','eye-comfort']]) {
    await hit('open worksheet display options', '.worksheet-display');
    await hit(command, menu(command));
    assert.equal(await evaluate(`${ui(grid)}.hasAttribute(${JSON.stringify('data-'+property)})`),true);
  }
  assert.notEqual(await evaluate(`getComputedStyle(${ui(cell('B4'))}).backgroundImage`),'none');
  assert.notEqual(await evaluate(`getComputedStyle(${ui(cell('C2'))}).backgroundImage`),'none');
  assert.equal(await evaluate(`getComputedStyle(${ui(header)}).backgroundColor`),'rgb(202, 227, 210)');
  assert.equal(await evaluate(`getComputedStyle(${ui(grid)}).backgroundColor`),'rgb(244, 246, 232)');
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

  await select('B2:C5');
  const number = prefix => evaluate(ui('[data-summary=' + prefix + ']') + '?.dataset.value');
  await until(async () => await number('count') === '7' && await number('sum') === '230', 'selection stats read the complete native range');
  assert.ok(Math.abs(Number(await number('average')) - 230/6) < 1e-9);
  passed('XLSX-R028');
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
  await until(() => evaluate('document.fullscreenElement === ' + ui(grid)), 'grid is the actual fullscreen surface');
  await mouseClick('.worksheet-exit-fullscreen');
  await until(() => evaluate('document.fullscreenElement === null'), 'fullscreen grid exits to the workbench');
  passed('XLSX-E034');

  await select('D62');
  const readScroll = await evaluate(ui(scroller) + '.scrollTop');
  assert.ok(readScroll > 200);
  await hit('enter native workbook edit mode',mode('编辑'));
  await wait(formula,'editing formula bar');
  await select('B4');
  await pressEnter(formula,'34');
  await until(async () => await text(cell('B4')) === '34', 'editing native B4 updates the grid');
  await wait('.sheet-dirty-status:not([hidden])','status bar reports the unsaved workbook');
  passed('XLSX-E011');

  await hit('return to workbook preview',mode('只读'));
  await wait(activeCell('D62'),'preview restores its original anchor');
  assert.equal(await value(nameBox),'D62');
  assert.ok(Math.abs(await evaluate(ui(scroller) + '.scrollTop') - readScroll) < 2);
  passed('XLSX-E002');
  await select('B4');
  assert.equal(await text(cell('B4')),'34');
  passed('XLSX-E028');
  await hit('return to workbook editing',mode('编辑'));
  await wait('.worksheet-formula-editing ' + '+ ' + grid, 'editing mode has its own selection');
  await wait(activeCell('B4'),'edit mode restores its active cell');
  assert.equal(await value(nameBox),'B4');
  passed('XLSX-E003');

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
  assert.equal(await value(nameBox),'B2:C4,B6:C6');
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
  await mouseClick(tool('排序'));
  await wait('.form-popover input[aria-label="区域"]','wide Dock can invoke the native sort control directly');
  await key('Escape');
  await until(() => evaluate('!' + ui('.form-popover')), 'dismiss the sort form on the wide Dock');
  await mouseClick(cell('C4'));
  await wait(activeCell('C4'),'wide Dock still supports direct pointer selection on the grid');
  assert.equal(await text(activeCell('C4')),'50');
  await shot('xlsx-46-wide-ribbon-and-grid');
  passed('XLSX-E005','XLSX-V400');
  await hit('select worksheet View tab',tab('view'));
  await wait(tool('属性窗格'),'worksheet view includes properties');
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

  await mouseClick(chart);
  await until(() => evaluate(`${ui(tab('drawing'))}?.getAttribute('aria-selected') === 'true' && ${ui(chart)}?.classList.contains('office-active-object')`),
    'chart selection brings native chart ribbon to the foreground');
  passed('XLSX-E006');
  const initialWidth = await evaluate(ui('.office-center') + '.clientWidth');
  const grip = await xy('.word-properties-grip:not([hidden])');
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
  await hit('narrow workbook ribbon exposes group overflow','.document-ribbon .office-group-overflow:not([hidden])');
  await hit('open the omitted Editing group',menu('编辑'));
  const narrowFind = '.office-group-popup button[aria-label="查找"]';
  await hit('execute Find from the narrow overflow menu',narrowFind);
  const find = '.sheet-find-dialog[open]';
  await wait(find,'narrow Dock executes the Find command');
  await evaluate(`(() => {
    const field = ${ui(find + ' input[type=search]')};
    field.value = 'Pending';
    field.dispatchEvent(new Event('input',{bubbles:true}));
  })()`);
  await hit('run the native worksheet search',find + ' button[aria-label="查找匹配项"]');
  await wait(find + ' [data-sheet-find-cell="B5"]','the narrow overflow Find actually reads a native cell');
  await shot('xlsx-46-narrow-overflow-executed');
  await key('Escape');
  await resize(1480,960);
  await frame();
  passed('XLSX-E007','XLSX-V401');

  await select('C4');
  await hit('select worksheet view commands',tab('view'));
  await hit('apply native worksheet split view',tool('拆分视图'));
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
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx46-grid-workbench-reopened.xlsx'));
  await shot('xlsx-46-saved-grid-workbench-reopened');
  passed('XLSX-E037');
}
