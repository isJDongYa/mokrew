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
import { chmodSync, closeSync, copyFileSync, existsSync, openSync, readFileSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const draftFixture = 'xlsx-47-retention-draft-journey.xlsx';
const externalFixture = 'xlsx-47-retention-disk-update.xlsx';
const preserved = 'xlsx-47-retention-draft-journey-draft.xlsx';
const blank = 'Intake calibration blank.xlsx';
export const xlsxEditingFixtures = [draftFixture,externalFixture];
const grid = '.worksheet-grid:not([hidden])';
const cell = ref => grid + ' td[data-cell=' + JSON.stringify(ref) + ']';
const active = ref => cell(ref) + '.worksheet-active-cell';
const modeEdit = '.document-mode[aria-label="编辑"]';
const tab = name => '.tab button.title[aria-label=' + JSON.stringify(name) + ']';
const ribbon = name => '.office-quick-actions button[aria-label=' + JSON.stringify(name) + ']';
const menu = name => '[role=menuitem][aria-label=' + JSON.stringify(name) + ']';
const nameBox = '.worksheet-formula:not([hidden]) > input:first-child';
const formula = '.worksheet-formula-editing > .worksheet-formula-input';
const editor = '.worksheet-editing .worksheet-cell-input';
const sheet = 'workbook:sheet:1';

export function checkXlsxDraftLifecycle(context) {
  return checkXlsxEditing(context, true);
}

export async function checkXlsxEditing({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,hit,click,toggleMax,resize,
  project,savedChecklistSamples,host,firstChat,call,pressEnter,valueOf,ui,passed}, draftOnly = false) {
  const wait = (selector,description) => until(() => evaluate('Boolean('+ui(selector)+')'),description);
  const hidden = (selector,description) => until(() => evaluate('!'+ui(selector)),description);
  const cellValue = (ref,value) => until(() => evaluate(ui(cell(ref)) + '?.textContent.trim() === ' + JSON.stringify(value)),
    ref + ' displays ' + value);
  const status = id => host.runtime.dispatch('document.status',{id});
  const clickMode = async () => {
    if (!await evaluate('Boolean('+ui(formula)+')')) await hit('edit the open native workbook',modeEdit);
    await wait(formula,'editable formula bar');
  };
  const select = async ref => { await pressEnter(nameBox,ref); await wait(active(ref),'worksheet selection '+ref) };
  const key = async (key, modifiers = 0) => {
    const codes = {F2:113, Enter:13, Escape:27, '1':49};
    await call('Input.dispatchKeyEvent',{type:'keyDown',key,code:key,windowsVirtualKeyCode:codes[key],modifiers});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key,code:key,windowsVirtualKeyCode:codes[key],modifiers});
  };
  const pressIme = (text, index) => call('Input.imeSetComposition',{text,selectionStart:index,selectionEnd:index});
  const editorClosed = () => hidden(editor,'single cell provisional editor closed');
  const path = join(project,draftFixture);
  async function selectChat(name) {
    const session = host.runtime.snapshot().sessions.find(item => item.name === name);
    assert.ok(session,'test conversation exists');
    const row = '[data-session=' + JSON.stringify(session.id) + '] .tree-label';
    if (!await evaluate('Boolean('+ui(row)+')')) await hit('open the conversation tree','#activity [data-rail-view=sessions]');
    await hit('switch to conversation ' + name,row);
    await until(() => evaluate(ui('[data-window=session] .window-title')+'?.textContent === '+JSON.stringify(name)),
      'selected conversation ' + name);
  }
  async function showFiles() {
    const picker = 'select[aria-label="文件工作区"]';
    if (!await evaluate('Boolean('+ui(picker)+')')) await hit('show Files dock','#activity [data-rail-view=files]');
    await wait(picker,'workspace file chooser is available');
    const workspace = host.runtime.snapshot().workspaces.find(item => item.path === project);
    assert.ok(workspace);
    await valueOf(picker,workspace.id);
  }
  await resize(1536,960);
  await selectChat('Desktop fixture session');
  await showFiles();
  await openOffice(draftFixture,grid);
  const id = await activeDocument();
  await clickMode();
  const source = await status(id);
  await select('B2');
  await key('F2');
  await wait(editor,'native XLSX in-cell editor supports composition');
  await evaluate(ui(editor)+'.select()');
  await pressIme('待取消',3);
  assert.equal(await evaluate(ui(editor)+'.value'),'待取消');
  await pressIme('',0);
  await key('Escape');
  await editorClosed();
  await cellValue('B2','Pending inspection');
  assert.equal((await status(id)).revision,source.revision);
  passed('XLSX-E016');

  await key('F2');
  await wait(editor,'open the XLSX editor for IME commit');
  await evaluate(ui(editor)+'.select()');
  await pressIme('jiǎo yàn',8);
  await pressIme('校验完毕',4);
  assert.equal((await status(id)).revision,source.revision);
  await call('Input.insertText',{text:'校验完毕'});
  await key('Enter');
  await cellValue('B2','校验完毕');
  await wait(active('B3'),'Enter advances to the next visible native cell after IME commit');
  assert.equal((await status(id)).cursor,source.cursor+1);
  assert.equal((await status(id)).revision,source.revision+1);
  passed('XLSX-E015');

  await select('C5');
  await hit('undo single native cell edit',ribbon('撤销'));
  await cellValue('B2','Pending inspection');
  await wait(active('B2'),'undo recovers the pre-edit cell, independent of the later selection');
  passed('XLSX-E017');
  await select('A5');
  await hit('redo single native cell edit',ribbon('重做'));
  await cellValue('B2','校验完毕');
  await wait(active('B3'),'redo recovers the post-edit cell, independent of the later selection');
  passed('XLSX-E018');

  await hit('request close on dirty worksheet',tab(draftFixture)+' ~ .tab-close');
  const close = '.editor-close-dialog[open]';
  await wait(close,'close asks what to do with the unsaved native workbook');
  assert.ok(await evaluate(`Array.from(${ui(close)}.querySelectorAll('button')).some(button => button.textContent.includes('保存'))`));
  assert.ok(await evaluate(`Array.from(${ui(close)}.querySelectorAll('button')).some(button => button.textContent.includes('不保存'))`));
  await hit('cancel closing to preserve workbook draft',close + ' button[aria-label="取消"]');
  await cellValue('B2','校验完毕');
  assert.equal((await status(id)).dirty,true);
  passed('XLSX-E023');

  await select('C2');
  await key('1',2);
  const dialog = '.sheet-cell-format[open]';
  await wait(dialog,'native Format Cells opens from Ctrl+1');
  assert.notEqual(await evaluate(`getComputedStyle(${ui(dialog)}).backgroundColor`),'rgba(0, 0, 0, 0)',
    'Format Cells uses an opaque workbench panel');
  const section = id => dialog + ' #sheet-cell-format-pane-' + id;
  const formatTab = id => dialog + ' [data-format-tab=' + JSON.stringify(id) + ']';
  assert.deepEqual(await evaluate(`Array.from(${ui(dialog)}.querySelectorAll('[role=tab]'), tab => tab.dataset.formatTab)`),
    ['number','alignment','font','border','fill','protection']);
  await evaluate(`(() => {
    const input = ${ui(section('number')+' input')};
    input.value = '0.00';
    input.dispatchEvent(new Event('input',{bubbles:true}));
  })()`);
  await until(() => evaluate(ui(section('number') + ' output') + '?.value === "618.00"'),'number preview evaluates the selected native value');
  await hit('open alignment settings',formatTab('alignment'));
  await valueOf(section('alignment') + ' select','center');
  await hit('open Font settings',formatTab('font'));
  await click(section('font') + ' input[type=checkbox]');
  await hit('open border settings',formatTab('border'));
  await valueOf(section('border') + ' select','thin');
  await hit('apply the pen to the perimeter',section('border')+' [data-preset="outside"]');
  await hit('open fill settings',formatTab('fill'));
  await valueOf(section('fill') + ' select','solid');
  await hit('open protection settings',formatTab('protection'));
  await click(section('protection') + ' input[type=checkbox]');
  await shot('xlsx-47-format-cells-six-categories');
  await hit('apply all six categories as a native style transaction',dialog + ' button[type=submit]:not(:disabled)');
  await hidden(dialog,'style transaction closes the cell formatting dialog');
  await cellValue('C2','618.00');
  const view = ref => host.runtime.dispatch('document.preview',{id,view:'grid',sheet,rowStart:1,columnStart:1,rowCount:6,columnCount:4})
    .then(data => data.content.rows.flatMap(row=>row.cells).find(cell=>cell.ref===ref));
  const style = (await view('C2')).style;
  assert.deepEqual([style.numberFormat,style.textAlign,style.fontWeight,style.locked],['0.00','center',700,false]);
  assert.match(style.borderTop,/solid/u);
  assert.equal(style.backgroundColor.toLowerCase(),'#e2ece8');
  passed('XLSX-E042');

  await toggleMax(false);
  await selectChat('Desktop second session');
  await hidden(tab(draftFixture),'the other conversation cannot access the workbook editor tab');
  await selectChat('Desktop fixture session');
  if (!await evaluate('Boolean('+ui(tab(draftFixture))+')')) await hit('restore the workbook editing dock','#activity [data-rail-view=editor]');
  await hit('reactivate workbook in its originating conversation',tab(draftFixture));
  await cellValue('B2','校验完毕');
  await cellValue('C2','618.00');
  assert.equal(await activeDocument(),id);
  assert.equal((await status(id)).dirty,true);
  passed('XLSX-E024');

  const disk = readFileSync(join(project,externalFixture));
  await showFiles();
  await openOffice(externalFixture,grid);
  await cellValue('B2','External correction');
  await hit('reactivate original draft workbook',tab(draftFixture));
  await cellValue('B2','校验完毕');
  await hit('temporarily show independent workbook',tab(externalFixture));
  await cellValue('B2','External correction');
  copyFileSync(join(project,externalFixture),path);
  await hit('open original draft after its source bytes change',tab(draftFixture));
  const gate = '.xlsx-draft-gate';
  await wait(gate,'source revision gate appears before painting workbook draft');
  assert.equal(await evaluate('!'+ui(grid)),true);
  assert.equal((await status(id)).version,source.version);
  await shot('xlsx-47-draft-source-version-gate');
  await hit('open the retained workbook draft explicitly',gate+' button[aria-label="打开本地草稿"]');
  await cellValue('B2','校验完毕');
  assert.equal((await status(id)).dirty,true);
  assert.deepEqual(readFileSync(path),disk);
  passed('XLSX-E022');

  await hit('try to save after the disk workbook changed',ribbon('保存'));
  const conflict = '.xlsx-save-conflict[open]';
  await wait(conflict,'save failure surfaces the workbook draft conflict');
  assert.equal((await status(id)).dirty,true);
  await cellValue('B2','校验完毕');
  assert.deepEqual(readFileSync(path),disk);
  passed('XLSX-E020');
  await hit('continue editing the retained draft',conflict+' button[aria-label="取消"]');
  await hidden(conflict,'the save conflict closes after keeping the draft');
  await select('D2');
  await pressEnter(formula,'Edited after the disk conflict');
  await cellValue('D2','Edited after the disk conflict');
  assert.equal((await status(id)).dirty,true);
  assert.deepEqual(readFileSync(path),disk);
  await hit('save the edited draft after its disk conflict',ribbon('保存'));
  await wait(conflict,'the original is still protected after another draft edit');
  await hit('save the native workbook draft to an independent path',conflict+' button[aria-label="另存工作簿草稿"]');
  const picker = '.path-picker[open]';
  const accept = picker+' .path-picker-accept:not(:disabled)';
  await wait(accept,'sibling save path picker is ready');
  assert.equal(await evaluate(ui(picker+' .path-picker-details input')+'.value'),preserved);
  await click(accept);
  const saved = join(project,preserved);
  await until(async () => existsSync(saved) && (await status(id)).path === saved && !(await status(id)).dirty,
    'saving native draft leaves source untouched and persists the independent file');
  assert.deepEqual(readFileSync(path),disk);
  assert.match(Buffer.from(unzipSync(readFileSync(saved))['xl/worksheets/sheet1.xml']).toString(),/校验完毕/u);
  if (savedChecklistSamples) copyFileSync(saved,join(savedChecklistSamples,'xlsx47-safe-source-draft.xlsx'));
  await toggleMax(false);
  const activeTab = '[data-view=document] .tab[data-active=true]';
  const savedKey = await evaluate(ui(activeTab) + '.dataset.tabKey');
  assert.deepEqual(JSON.parse(savedKey).slice(0, 2), ['local-file', saved]);
  assert.equal(await activeDocument(), id, 'Save As updates the file tab while keeping the active document session');
  const savedTab = '[data-view=document] .tab[data-tab-key=' + JSON.stringify(savedKey) + ']';
  await until(() => evaluate(ui(savedTab + ' .tab-name') + '?.textContent === ' + JSON.stringify(preserved)),
    'the active workbook tab takes the saved copy name');
  await hit('close the clean saved-as editor session', savedTab + ' .tab-close');
  await hidden(savedTab, 'saved copy tab closed');
  await host.runtime.dispatch('document.discard',{id});
  await showFiles();
  await openOffice(preserved,grid);
  assert.notEqual(await activeDocument(),id);
  await cellValue('B2','校验完毕');
  await cellValue('C2','618.00');
  await cellValue('D2','Edited after the disk conflict');
  passed('XLSX-E021','XLSX-V408');

  if (draftOnly) {
    const previous = await evaluate(ui(cell('B4'))+'?.textContent.trim()') ?? '';
    const preservedBytes = readFileSync(saved);
    const closeCopy = async label => {
      const openId = await activeDocument();
      await toggleMax(false);
      await hit('request close on the edited copy',savedTab+' .tab-close');
      await wait(close,'the copy prompts before closing a dirty workbook');
      await hit(label,close+' button[aria-label='+JSON.stringify(label)+']');
      await hidden(savedTab,'the edited copy was closed');
      if (label==='保存') await host.runtime.dispatch('document.discard',{id:openId});
      await showFiles();
      await openOffice(preserved,grid);
      assert.notEqual(await activeDocument(),openId);
    };
    await clickMode();
    await select('B4');
    await pressEnter(formula,'Discard this cell edit');
    await cellValue('B4','Discard this cell edit');
    await closeCopy('不保存');
    assert.deepEqual(readFileSync(saved),preservedBytes);
    await cellValue('B4',previous);
    await clickMode();
    await select('B4');
    await pressEnter(formula,'Saved on closing the copy');
    await cellValue('B4','Saved on closing the copy');
    await hit('undo the edit before closing the copy',ribbon('撤销'));
    await cellValue('B4',previous);
    await hit('redo the edit before closing the copy',ribbon('重做'));
    await cellValue('B4','Saved on closing the copy');
    await closeCopy('保存');
    await cellValue('B4','Saved on closing the copy');
    await cellValue('B2','校验完毕');
    await cellValue('C2','618.00');
    await cellValue('D2','Edited after the disk conflict');
    assert.deepEqual(readFileSync(path),disk);
    const savedCell = (await host.runtime.dispatch('document.preview',{
      id:await activeDocument(),view:'grid',sheet,rowStart:4,columnStart:2,rowCount:1,columnCount:1,
    })).content.rows.flatMap(row=>row.cells).find(cell=>cell.ref==='B4');
    assert.deepEqual([savedCell.value,savedCell.textKind],['Saved on closing the copy','text']);
    await shot('xlsx-visual-ui-039-save-and-close-reopened');
    if (savedChecklistSamples) copyFileSync(saved,join(savedChecklistSamples,'xlsx47-save-and-close-reopened.xlsx'));
    console.log('XLSX GUI draft lifecycle confirmed: cancel, retain through an external disk change, save as, discard, save and close, reopen.');
    return;
  }

  await clickMode();
  await select('B4');
  await pressEnter(formula,'Calibrated from GUI');
  await cellValue('B4','Calibrated from GUI');
  const native = await activeDocument();
  const entry = host.runtime.store.read().documents.find(item=>item.id===native);
  assert.equal(entry.shared,true);
  const workspace=host.runtime.snapshot().workspaces.find(item=>item.path===project);
  assert.ok(workspace);
  const invoke=async(name,input)=>{
    let result=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,session:firstChat.id,name,input});
    if(result.detailResource)result=JSON.parse(host.runtime.resources.bytes(result.detailResource).toString());
    return result;
  };
  // A shared GUI document can only be read through the desktop projection.
  // Agent tools must open a session-scoped document, even for the same path.
  const blocked=await invoke('document_read',{id:native,xlsx:{scope:'cell',sheetId:sheet,cell:'B4'}})
    .catch(error=>({ok:false,text:error.message}));
  assert.equal(blocked.ok,false);
  assert.match(JSON.stringify(blocked),/当前 Agent 会话/u);
  const opened=await invoke('document_open',{path:preserved});
  assert.equal(opened.ok,true,opened.text);
  const agentId=JSON.parse(opened.text).id;
  assert.notEqual(agentId,native);
  const read=(id,selector)=>host.runtime.dispatch('document.preview',{id,view:'xlsx-agent-ast',selector});
  const agentRead=async(xlsx)=>{
    const result=await invoke('document_read',{id:agentId,xlsx});
    assert.equal(result.ok,true,result.text);
    return JSON.parse(result.text);
  };
  const agentView=await agentRead({scope:'cell',sheetId:sheet,cell:'B4'});
  assert.equal(agentView.content.kind,'xlsx.ast-selection');
  assert.notEqual(agentView.content.xlsx.cell.value,'Calibrated from GUI');
  const sourceView = await read(native, { scope: 'cell', sheetId: sheet, cell: 'B4' });
  assert.equal(sourceView.document.id,native);
  assert.equal(sourceView.content.kind, 'xlsx.ast-selection');
  assert.equal(sourceView.content.xlsx.cell.value, 'Calibrated from GUI');
  assert.equal(sourceView.content.xlsx.sheet.id, sheet);
  const edit = {id:native,revision:sourceView.document.revision,command:{
    kind:'document.batch',commands:[
      {kind:'sheet.insertRows',sheetId:sheet,beforeRow:3,count:1},
      {kind:'sheet.setCell',sheet,cell:'B3',value:'Typed Agent calibration'},
    ],
  }};
  const completed=await invoke('document_edit',{...edit,id:agentId,revision:agentView.document.revision});
  assert.equal(completed.ok,true,completed.text);
  assert.equal(completed.value.revision,agentView.document.revision+1);
  assert.equal((await agentRead({scope:'cell',sheetId:sheet,cell:'B3'})).content.xlsx.cell.value,'Typed Agent calibration');
  assert.equal((await status(native)).revision,edit.revision);
  const uiChange=await host.runtime.dispatch('document.command',edit);
  assert.equal(uiChange.revision,edit.revision+1);
  await cellValue('B3','Typed Agent calibration');
  await cellValue('B5','Calibrated from GUI');
  assert.equal(await activeDocument(),native);
  passed('XLSX-E025','XLSX-E027');
  const diskBefore = readFileSync(saved);
  const descriptor = openSync(saved,'r');
  const initialStat = statSync(saved);
  if (process.platform !== 'win32' && process.getuid?.() !== 0) {
    const directoryMode = statSync(project).mode & 0o777;
    try {
      chmodSync(project,0o555);
      await hit('attempt atomic XLSX save while the containing folder cannot be written',ribbon('保存'));
      await until(() => evaluate('/EACCES|EPERM|permission denied|operation not permitted/iu.test(document.querySelector("#notice").textContent)'),
        'show the operating system write failure in the workbench');
      assert.deepEqual(readFileSync(saved),diskBefore);
      const original = new TextDecoder().decode(unzipSync(readFileSync(saved))['xl/worksheets/sheet1.xml']);
      assert.match(original,/Edited after the disk conflict/u);
      assert.doesNotMatch(original,/Typed Agent calibration/u);
      assert.equal((await status(native)).dirty,true);
      await cellValue('B3','Typed Agent calibration');
      await shot('xlsx-47-atomic-save-permission-failure');
    } finally { chmodSync(project,directoryMode) }
  }
  try {
    await saveDocument();
    if (process.platform !== 'win32') {
      assert.notEqual(statSync(saved).ino,initialStat.ino);
      assert.deepEqual(readFileSync(descriptor),diskBefore);
      passed('XLSX-E029');
    }
  } finally { closeSync(descriptor) }
  await reopenSavedOffice(preserved,grid);
  await cellValue('B3','Typed Agent calibration');
  await cellValue('B5','Calibrated from GUI');
  const freshDocument = await activeDocument();
  assert.notEqual(freshDocument, native);
  const reopenedView = await read(freshDocument, { scope: 'range', sheetId: sheet, range: 'B3:B5' });
  assert.equal(reopenedView.document.id, freshDocument);
  assert.equal(reopenedView.content.xlsx.items.find(item => item.reference === 'B3').value, 'Typed Agent calibration');
  assert.equal(reopenedView.content.xlsx.items.find(item => item.reference === 'B5').value, 'Calibrated from GUI');
  if (process.platform !== 'win32' && process.getuid?.() !== 0) passed('XLSX-V407');
  const archived = Buffer.from(unzipSync(readFileSync(saved))['xl/worksheets/sheet1.xml']).toString();
  assert.match(archived,/Typed Agent calibration/u);
  if (savedChecklistSamples) copyFileSync(saved,join(savedChecklistSamples,'xlsx47-native-edits-reopened.xlsx'));
  await shot('xlsx-47-reopened-native-sheet-edits');
  await toggleMax(false);

  const blankPath = join(project,blank);
  const list = '.file-list[aria-label]';
  assert.equal(existsSync(blankPath),false);
  await evaluate(`(() => {
    const list = ${ui(list)};
    const r = list.getBoundingClientRect();
    list.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true,button:2,clientX:r.left+20,clientY:r.top+36}));
  })()`);
  await hit('open the native New Excel workbook command',menu('新建 Excel 工作簿'));
  const newPath = '.form-popover input';
  await wait(newPath,'new workbook asks for a filename');
  await valueOf(newPath,blank.replace(/\.xlsx$/u,''));
  await click('.form-popover button[type=submit]');
  await until(() => existsSync(blankPath), 'create and open a real blank worksheet package');
  await wait('.tab[data-active=true] button[aria-label='+JSON.stringify(blank)+']','native blank workbook has its own active tab');
  await wait(cell('A1'),'native blank workbook paints its first cell');
  assert.equal(await evaluate(ui(cell('A1'))+'.textContent.trim()'),'');
  const emptyParts = unzipSync(readFileSync(blankPath));
  assert.match(Buffer.from(emptyParts['xl/workbook.xml']).toString(),/name="Sheet1"/u);
  assert.match(Buffer.from(emptyParts['xl/worksheets/sheet1.xml']).toString(),/<sheetData\/>/u);
  await toggleMax(true);
  await clickMode();
  await select('A1');
  await pressEnter(formula,'First blank workbook revision');
  await cellValue('A1','First blank workbook revision');
  await saveDocument();
  await reopenSavedOffice(blank,grid);
  await cellValue('A1','First blank workbook revision');
  if (savedChecklistSamples) copyFileSync(blankPath,join(savedChecklistSamples,'xlsx47-native-blank-reopened.xlsx'));
  await shot('xlsx-47-native-blank-reopened');
  passed('XLSX-E030');
}
