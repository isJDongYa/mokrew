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
import { copyFileSync } from 'node:fs';
import { join } from 'node:path';

const fixture = 'xlsx-68-native-cut-reference-routing.xlsx';
export const xlsxVisualTransferFixtures = [fixture];
const frozenFixture = 'xlsx-06-frozen-panes-merged-grid.xlsx';
export const xlsxFrozenTransferFixtures = [frozenFixture];
const protectionFixture='xlsx-39-transitional-calibration-schema.xlsx';
export const xlsxCellAxisFixtures = [fixture,protectionFixture];
const filteredFixture='xlsx-57-retention-fill-series.xlsx';
const tableFixture='xlsx-04-tables-validation-review.xlsx';
export const xlsxInsertTransferFixtures=[fixture,frozenFixture,protectionFixture,tableFixture];
export const xlsxAxisReorderFixtures=[fixture,frozenFixture,filteredFixture,tableFixture];
const grid = '.worksheet-grid:not([hidden])';
const name = '.worksheet-formula-editing > input:first-child';
const bar = '.worksheet-formula-editing > .worksheet-formula-input';
const cell = ref => grid + ' td[data-cell=' + JSON.stringify(ref) + ']';
const action = label => '[role=menuitem][aria-label=' + JSON.stringify(label) + ']';
const history = label => '.office-quick-actions button:not(:disabled)[aria-label=' + JSON.stringify(label) + ']';

function selectionChecks({evaluate,ui,until}) {
  const range = ref => until(() => evaluate(ui(name)+'?.value === '+JSON.stringify(ref)), 'the selection is '+ref);
  const typed = async ref => {
    const [first,last] = ref.split(':');
    await range(first);
    await until(() => evaluate('Boolean('+ui(cell(first)+'.worksheet-active-cell')+')'),first+' is active within '+ref);
    if (!last) return;
    // Full axes extend beyond the painted cells. The selected heading records the entire axis.
    const heading = (axis,index) => grid+' [data-axis="'+axis+'"][data-index="'+index+'"][data-selected-heading]';
    const [,column,row] = /^([A-Z]+)([0-9]+)$/.exec(last);
    const end = column==='XFD' ? heading('row',row)
      : row==='1048576' ? heading('column',[...column].reduce((value,letter)=>value*26+letter.charCodeAt(0)-64,0))
      : cell(last)+'[aria-selected="true"]';
    await until(() => evaluate('Boolean('+ui(end)+')'),ref+' extends through '+last);
  };
  return {range,typed};
}

export async function checkXlsxVisualTransfer({ activeDocument, call, evaluate, hit, host, mouseClick, mousePoint, openOffice,
  pressEnter, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, ui, until }) {
  const wait = (selector, caption) => until(() => evaluate('Boolean(' + ui(selector) + ')'), caption);
  const {range,typed} = selectionChecks({evaluate,ui,until});
  const status = async () => host.runtime.dispatch('document.status',{ id:await activeDocument() });
  const visible = (ref, expected) => until(() => evaluate(ui(cell(ref)) + '?.textContent.trim() === ' + JSON.stringify(expected)), ref + ' displays ' + expected);
  const native = async () => Object.fromEntries((await host.runtime.dispatch('document.preview',{ id:await activeDocument(),
    view:'grid',sheet:'workbook:sheet:1',rowStart:1,rowCount:10,columnStart:1,columnCount:6,
  })).content.rows.flatMap(row => row.cells.map(item => [item.ref,item])));
  const select = async ref => { await pressEnter(name, ref); await typed(ref) };
  const modifier = process.platform === 'darwin' ? { key:'Meta', code:'MetaLeft', windowsVirtualKeyCode:91, modifiers:4 }
    : { key:'Control', code:'ControlLeft', windowsVirtualKeyCode:17, modifiers:2 };
  const pressModifier = type => call('Input.dispatchKeyEvent', { ...modifier, type, ...(type === 'keyUp' ? {modifiers:0} : {}) });
  const mode = value => wait(grid + '[data-range-dragging=' + JSON.stringify(value) + ']', 'the range preview shows ' + value);
  const feedback = caption => until(()=>evaluate(ui('.worksheet-entry-status')+'?.textContent.includes('+JSON.stringify(caption)+')'),
    'the worksheet reports '+caption);

  async function startDrag() {
    await select('A2:B3');
    const point = await evaluate(`(() => {
      const box = ${ui(cell('A2'))}.getBoundingClientRect();
      const x = box.left + box.width / 2, y = box.top + 2;
      if (!document.elementFromPoint(x,y)?.closest('td[data-cell="A2"]')) throw Error('the selected top edge is obscured');
      return { x, y };
    })()`);
    const target = await mousePoint(cell('D5'));
    await call('Input.dispatchMouseEvent',{type:'mouseMoved', ...point});
    await call('Input.dispatchMouseEvent',{type:'mousePressed', ...point, button:'left', buttons:1, clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseMoved', ...target, button:'left', buttons:1});
    await mode('move');
    await feedback(process.platform==='darwin'?'⌘ 复制':'Ctrl 复制');
    await wait(cell('D5')+'[data-range-overwrite]', 'the existing destination is marked during dragging');
    return modifiers => call('Input.dispatchMouseEvent',{
      type:'mouseReleased', ...target, button:'left', clickCount:1, modifiers,
    });
  }
  const confirm = () => wait(action('覆盖目标内容'),'dropping onto occupied cells opens the overwrite choice');

  await resize(1640,980);
  await openOffice(fixture,grid);
  await hit('edit the range transfer fixture','.document-mode[aria-label="编辑"]');
  await wait(name,'editable worksheet controls are ready');
  await select('D5');
  await pressEnter(bar,'999');
  await visible('D5','999');
  const before = await status();
  const original = await native();
  const dropCancelled = await startDrag();
  await dropCancelled(0);
  await confirm();
  assert.ok(await evaluate('Array.from(document.querySelectorAll(".menu-label")).some(node => node.textContent.includes("D5:E6"))'));
  assert.equal((await status()).revision,before.revision);
  await shot('xlsx-visual-062-destination-confirmation');
  await mouseClick(action('取消'));
  await typed('A2:B3');
  assert.deepEqual(await native(),original);

  const dropMoved = await startDrag();
  await dropMoved(0);
  await confirm();
  await mouseClick(action('覆盖目标内容'));
  await visible('E5','12.0 kPa');
  await range('D5:E6');
  assert.equal((await status()).cursor,before.cursor + 1);
  let changed = await native();
  assert.ok(!changed.A2?.occupied);
  assert.deepEqual([changed.E5.formula,changed.E6.formula,changed.C2.formula],['D5*3','D6*$A$7','$D$5']);
  assert.deepEqual(changed.A7,original.A7);
  await hit('undo dragging the full record',history('撤销'));
  await visible('D5','999');
  assert.deepEqual(await native(),original);
  await hit('redo dragging the full record',history('重做'));
  await visible('E5','12.0 kPa');
  await hit('restore the original range for copying',history('撤销'));
  await visible('D5','999');

  const dropCopied = await startDrag();
  await pressModifier('keyDown');
  await mode('copy');
  await feedback('复制到 D5:E6');
  await pressModifier('keyUp');
  await mode('move');
  await pressModifier('keyDown');
  await mode('copy');
  await dropCopied(modifier.modifiers);
  await pressModifier('keyUp');
  await confirm();
  await mouseClick(action('覆盖目标内容'));
  await visible('E6','200.0 kPa');
  changed = await native();
  assert.deepEqual(changed.B2,original.B2);
  assert.deepEqual(changed.C2,original.C2);
  assert.deepEqual([changed.E5.formula,changed.E6.formula],['D5*3','D6*$A$7']);
  await hit('undo a single copied range',history('撤销'));
  await visible('D5','999');
  assert.deepEqual(await native(),original);
  await hit('redo a single copied range',history('重做'));
  await visible('E6','200.0 kPa');
  await saveDocument();
  if (savedChecklistSamples) copyFileSync(join(project,fixture),join(savedChecklistSamples,'xlsx-visual-shifted-range-reopened.xlsx'));
  await reopenSavedOffice(fixture,grid);
  await visible('E6','200.0 kPa');
  assert.deepEqual(await native(),changed);
  await shot('xlsx-visual-059-dragged-copy-reopened');
  console.log('XLSX-059 XLSX-060 XLSX-062: physical range drags, modifier handoff, overwrite confirmation/cancel, formula translation and reopened history checked.');
}

export async function checkXlsxFrozenTransfer({activeDocument,call,evaluate,gridValue,hit,host,mouseClick,mousePoint,openOffice,
  pressEnter,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until}) {
  const sheet = 'Readings';
  const wait = (selector,caption)=>until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const status = async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const read = async()=>Object.fromEntries((await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',
    sheet:'workbook:sheet:1',rowStart:1,rowCount:16,columnStart:1,columnCount:7,
  })).content.rows.flatMap(row=>row.cells).map(cell=>[cell.ref,cell]));
  const {range,typed} = selectionChecks({evaluate,ui,until});
  const choose = async value=>{
    const revision = String((await status()).revision);
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision === '+JSON.stringify(revision)),'the sheet has rendered revision '+revision);
    await pressEnter(name,value);
    await typed(value);
  };
  const compare = async(expected,description)=>until(async()=>JSON.stringify(await read())===JSON.stringify(expected),description);
  async function drag(destination,expected) {
    await choose('D2:E3');
    const from = await evaluate(`(() => {
      const rect = ${ui(cell('E2'))}.getBoundingClientRect();
      return {x:rect.left+rect.width/2,y:rect.top+1.5};
    })()`);
    const to = await mousePoint(cell(destination));
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...from,button:'left',buttons:1,clickCount:1});
    assert.equal(await evaluate('Boolean('+ui(grid+'[data-range-dragging]')+')'),false);
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...to,button:'left',buttons:1});
    await until(()=>evaluate(ui('.worksheet-entry-status')+'?.textContent.includes('+JSON.stringify('移动到 '+expected)+')'),
      'the grabbed second column keeps its offset and shows '+expected);
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...to,button:'left',buttons:0,clickCount:1});
    await wait(action('覆盖目标内容'),'existing data prompts before the move');
  }
  await resize(1580,960);
  await openOffice(frozenFixture,grid);
  await hit('edit the frozen workbook','.document-mode[aria-label="编辑"]');
  await wait(bar,'the native formula bar is ready');
  for (const [ref,value,shown] of [['D2','31','31'],['D3','32','32'],['E2','=D2+$D$5','75'],['E3','=D3+$D$5','76'],['F6','=D2','31']]) {
    await choose(ref);
    await pressEnter(bar,value);
    await gridValue(sheet,ref,shown);
  }
  const before = await status(), original = await read();
  const target = 'D12:E13';
  await drag('E12',target);
  const caption = '.menu-label';
  assert.ok(await evaluate(ui(caption)+'?.textContent.includes("1 个隐藏行")'));
  assert.equal((await status()).revision,before.revision);
  await shot('xlsx-visual-059-hidden-frozen-destination');
  await mouseClick(action('取消'));
  await typed('D2:E3');
  assert.deepEqual(await read(),original);
  await drag('E12',target);
  await mouseClick(action('覆盖目标内容'));
  await range(target);
  await gridValue(sheet,'E12','75');
  const hidden = await read();
  assert.equal((await status()).cursor,before.cursor+1);
  assert.deepEqual([hidden.D12.rawValue,hidden.D13.rawValue,hidden.E12.formula,hidden.E13.formula,hidden.F6.formula],
    ['31','32','D12+$D$5','D13+$D$5','D12']);
  assert.deepEqual(hidden.D14,original.D14);
  assert.deepEqual(hidden.E12.style,original.E2.style);
  await hit('undo the cross-frozen move',history('撤销'));
  await compare(original,'a single undo restores the frozen and hidden values');
  await hit('redo the cross-frozen move',history('重做'));
  await compare(hidden,'a single redo restores the moved sheet and references');
  await hit('restore the starting range for the overlap check',history('撤销'));
  await compare(original,'the original state is restored before dragging onto the source');
  await drag('E3','D3:E4');
  await mouseClick(action('覆盖目标内容'));
  await range('D3:E4');
  await gridValue(sheet,'E4','76');
  const overlap = await read();
  assert.equal((await status()).cursor,before.cursor+1);
  assert.deepEqual([overlap.D3.rawValue,overlap.D4.rawValue,overlap.E3.formula,overlap.E4.formula,overlap.F6.formula],
    ['31','32','D3+$D$5','D4+$D$5','D3']);
  assert.equal(overlap.D2?.occupied ?? false,false);
  assert.deepEqual(overlap.D13,original.D13);
  await hit('undo the overlapping move',history('撤销'));
  await compare(original,'one undo restores the overlapped source and target');
  await hit('redo the overlapping move',history('重做'));
  await compare(overlap,'one redo preserves both source cells through the overlap');
  await saveDocument();
  await reopenSavedOffice(frozenFixture,grid);
  await gridValue(sheet,'E4','76');
  const reopened = await read();
  for (const ref of ['D2','D3','D4','D13','E3','E4','F6','B2']) {
    const state = cell=>[cell?.rawValue,cell?.textKind,cell?.formula,cell?.styleId,cell?.occupied ?? false];
    assert.deepEqual(state(reopened[ref]),state(overlap[ref]),ref);
  }
  if (savedChecklistSamples) copyFileSync(join(project,frozenFixture),join(savedChecklistSamples,'xlsx-visual-059-overlap-reopened.xlsx'));
  await shot('xlsx-visual-059-overlap-reopened');
  console.log('XLSX-059: frozen-to-scrollable moves, hidden destination, nonzero grab offset, overlap, cancellation, undo/redo and native reopen verified.');
}

export async function checkXlsxInsertTransfer({activeDocument,call,evaluate,hit,host,mousePoint,openOffice,pressEnter,
  project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,toggleMax,ui,until,gridValue}) {
  const wait = (selector,caption)=>until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const status = async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const read = async()=>Object.fromEntries((await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',
    sheet:'workbook:sheet:1',rowStart:1,rowCount:18,columnStart:1,columnCount:8,
  })).content.rows.flatMap(row=>row.cells).map(item=>[item.ref,item]));
  const {range,typed} = selectionChecks({evaluate,ui,until});
  const payload=item=>[item?.rawValue,item?.textKind,item?.formula,item?.styleId ?? '0',item?.occupied ?? false];
  const signature=snapshot=>Object.entries(snapshot).map(([ref,item])=>[ref,payload(item)]);
  const compare = (expected,description)=>until(async()=>JSON.stringify(signature(await read()))===JSON.stringify(signature(expected)),description);
  const visible = (ref,value)=>until(()=>evaluate(ui(cell(ref))+'?.textContent.trim() === '+JSON.stringify(value)),ref+' displays '+value);
  const edit = async()=>{
    if (!await evaluate('Boolean('+ui(name)+')')) await hit('edit the worksheet copy','.document-mode[aria-label="编辑"]');
    await wait(bar,'the editable formula bar is ready');
  };
  const choose = async value=>{
    const revision=String((await status()).revision);
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision === '+JSON.stringify(revision)),'the sheet displays revision '+revision);
    await pressEnter(name,value);
    await typed(value);
  };
  const key = (type,key,code,windowsVirtualKeyCode,modifiers=0)=>
    call('Input.dispatchKeyEvent',{type,key,code,windowsVirtualKeyCode,modifiers});
  async function drag(source,destination,axis,target) {
    await choose(source);
    const from = await evaluate(`(() => {
      const rect = ${ui(cell(source.split(':')[0]))}.getBoundingClientRect();
      const x=rect.left+rect.width/2,y=rect.top+2;
      if (!document.elementFromPoint(x,y)?.closest('td[data-cell="'+${JSON.stringify(source.split(':')[0])}+'"]')) {
        throw Error('the source border does not receive the drag');
      }
      return {x,y};
    })()`);
    const to = await mousePoint(cell(destination));
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...from,button:'left',buttons:1,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...to,button:'left',buttons:1});
    await wait(grid+'[data-range-dragging="move"]','the regular move preview is active');
    await key('rawKeyDown','Shift','ShiftLeft',16,8);
    await wait(cell(destination)+'[data-insert-edge='+JSON.stringify(axis)+']','the insertion line is at '+destination);
    assert.equal(await evaluate('Boolean('+ui(cell(destination)+'[data-range-overwrite]')+')'),false);
    assert.ok(await evaluate(ui('.worksheet-entry-status')+'?.textContent.includes('+JSON.stringify('插入到 '+target)+')'));
    assert.ok(await evaluate(ui('.worksheet-entry-status')+'?.textContent.includes('+JSON.stringify(axis==='right'?'右移':'下移')+')'));
    return async cancel=>{
      if (cancel) {
        await key('rawKeyDown','Escape','Escape',27,8);
        await key('keyUp','Escape','Escape',27,8);
      }
      await call('Input.dispatchMouseEvent',{type:'mouseReleased',...to,button:'left',buttons:0,clickCount:1,modifiers:8});
      await key('keyUp','Shift','ShiftLeft',16);
      await until(()=>evaluate('!'+ui(grid+'[data-range-dragging]')),'the drop preview has cleared');
    };
  }
  await resize(1640,980);
  await openOffice(fixture,grid);
  await edit();
  for (const [ref,value,shown] of [['D5','999','999'],['A12','888','888'],['B12','=A12+1','889']]) {
    await choose(ref);
    await pressEnter(bar,value);
    await visible(ref,shown);
  }
  const before=await status(), original=await read();
  const cancelled=await drag('A2:B3','D5','right','D5:E6');
  assert.equal((await status()).revision,before.revision);
  await shot('xlsx-visual-061-insert-shift-right-preview');
  await cancelled(true);
  await typed('A2:B3');
  await compare(original,'cancelling retains the source and the destination');

  await (await drag('A2:B3','D5','right','D5:E6'))(false);
  await range('D5:E6');
  await visible('F5','999');
  const right=await read();
  assert.equal((await status()).cursor,before.cursor+1);
  assert.deepEqual([right.D5.rawValue,right.E5.formula,right.C2.formula,right.F5.textKind],
    ['4','D5*3','$D$5',original.D5.textKind]);
  assert.equal(right.A2?.occupied ?? false,false);
  assert.deepEqual(right.A7,original.A7);
  assert.deepEqual(right.E5.style,original.B2.style);
  await hit('undo inserting a range to the right',history('撤销'));
  await compare(original,'one undo restores both source and shifted data');
  await range('A2:B3');
  await hit('redo inserting a range to the right',history('重做'));
  await compare(right,'one redo restores the entire inserted range');
  await hit('restore the original workspace before inserting down',history('撤销'));
  await compare(original,'the initial right insertion has been undone');

  await (await drag('A2:B3','A12','down','A12:B13'))(false);
  await range('A12:B13');
  await visible('B14','889');
  const down=await read();
  assert.equal((await status()).cursor,before.cursor+1);
  assert.deepEqual([down.A12.rawValue,down.B12.formula,down.C2.formula,down.A14.rawValue,down.B14.formula],
    ['4','A12*3','$A$12','888','A14+1']);
  assert.equal(down.B12.styleId,original.B2.styleId);
  assert.equal(down.B14.textKind,original.B12.textKind);
  assert.deepEqual(payload(down.D5),payload(original.D5));
  await hit('undo inserting a range downward',history('撤销'));
  await compare(original,'one undo restores the shifted formula and the source');
  await hit('redo inserting a range downward',history('重做'));
  await compare(down,'one redo restores both ranges and dependent calculations');
  await saveDocument();
  await reopenSavedOffice(fixture,grid);
  await visible('B14','889');
  const reopen=await read();
  for (const ref of ['A2','B2','C2','A12','B12','A14','B14','D5','A7']) assert.deepEqual(payload(reopen[ref]),payload(down[ref]),ref);
  if (savedChecklistSamples) copyFileSync(join(project,fixture),join(savedChecklistSamples,'xlsx-visual-061-insert-reopened.xlsx'));

  await toggleMax(false);
  await openOffice(frozenFixture,grid);
  await edit();
  const protectedBefore=await status(), unchanged=await read();
  await (await drag('E4:F4','E8','down','E8:F8'))(false);
  await until(()=>evaluate('document.body.textContent.includes("移位区域包含合并单元格或结构化表格")'),'a merged cell blocks the insertion');
  assert.equal((await status()).revision,protectedBefore.revision);
  assert.deepEqual(await read(),unchanged);
  await typed('E4:F4');
  await shot('xlsx-visual-061-insert-merge-blocked');
  for (const [file,sheet,selected,target,preview,message] of [
    [tableFixture,'Review','H6:I6','F6','F6:G6','移位区域包含合并单元格或结构化表格'],
    [protectionFixture,'Calibration','B5','D5','D5','工作表受保护'],
  ]) {
    await toggleMax(false);
    await openOffice(file,grid);
    await edit();
    await gridValue(sheet,'A1');
    const before=await status(), original=await read();
    await (await drag(selected,target,'right',preview))(false);
    await until(()=>evaluate('document.body.textContent.includes('+JSON.stringify(message)+')'),'the workbook prevents the constrained insertion');
    assert.equal((await status()).revision,before.revision);
    await typed(selected);
    assert.deepEqual(await read(),original);
  }
  console.log('XLSX-061: right and down insertion, preview, cancel, merged, table and protected rejection, one history entry and native reopen verified.');
}

export async function checkXlsxCellAxes({activeDocument,call,evaluate,hit,host,mousePoint,openOffice,pressEnter,
  project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,toggleMax,ui,until}) {
  const row=index=>grid+' .worksheet-row-heads > [data-index='+JSON.stringify(String(index))+']';
  const column=index=>grid+' .worksheet-column-heads > [data-index='+JSON.stringify(String(index))+']';
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const read=async()=>Object.fromEntries((await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',
    sheet:'workbook:sheet:1',rowStart:1,rowCount:11,columnStart:1,columnCount:8,
  })).content.rows.flatMap(row=>row.cells).map(item=>[item.ref,item]));
  const revision=async()=>String((await status()).revision);
  const compare=async expected=>until(async()=>JSON.stringify(await read())===JSON.stringify(expected),
    'the workbook revision restores the native cells, formats and formulas');
  const {range,typed} = selectionChecks({evaluate,ui,until});
  const caption=scope=>until(()=>evaluate(ui('.menu-label')+'?.textContent.includes('+JSON.stringify(scope)+')'),'the context menu labels '+scope);
  const waitPaint=async()=>{
    const current=await revision();
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision === '+JSON.stringify(current)),'the open grid renders revision '+current);
  };
  const select=async ref=>{
    await waitPaint();
    await pressEnter(name,ref);
    await typed(ref);
  };
  async function context(selector) {
    const point=await mousePoint(selector);
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...point,button:'right',buttons:2,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...point,button:'right',buttons:0,clickCount:1});
  }
  const edit=async()=>{
    if (!await evaluate('Boolean('+ui(name)+')')) await hit('edit workbook geometry','.document-mode[aria-label="编辑"]');
  };
  async function mutate(menuSelector,scope,target,assertion,submenu,restore=false) {
    await waitPaint();
    const baseline=await status(), before=await read();
    await context(menuSelector);
    await caption(scope);
    if (submenu) {
      assert.equal(await evaluate(ui(action(submenu))+'?.getAttribute("aria-haspopup")'),'menu');
      await hit('open '+submenu,action(submenu));
    }
    await hit('apply '+target,action(target)+':not(:disabled)');
    await until(async()=> (await status()).cursor===baseline.cursor+1,'one transaction applies '+target);
    await waitPaint();
    const after=await read();
    assertion(before,after);
    await hit('undo '+target,history('撤销'));
    await compare(before);
    await hit('redo '+target,history('重做'));
    await compare(after);
    if (restore) {
      await hit('return to the previous revision',history('撤销'));
      await compare(before);
    }
    return after;
  }
  const state=cell=>[cell?.rawValue,cell?.textKind,cell?.formula,cell?.styleId,cell?.occupied ?? false];
  await resize(1560,940);
  await openOffice(fixture,grid);
  await edit();
  await select('A2:B3');
  await context(cell('B2'));
  await caption('A2:B3');
  await typed('A2:B3');
  assert.equal(await evaluate(ui(action('复制')+' .shortcut')+'?.textContent'),process.platform==='darwin'?'⌘C':'Ctrl+C');
  assert.ok(await evaluate('Boolean('+ui('.menu-separator')+')'));
  const escape={key:'Escape',code:'Escape',windowsVirtualKeyCode:27};
  for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,...escape});
  await context(row(2));
  await caption('行 2:3');
  await typed('A2:B3');
  for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,...escape});
  await select('D5');
  await mutate(cell('A2'),'A2','插入单元格，右移',(before,after)=>{
    assert.equal(after.A2?.occupied ?? false,false);
    assert.deepEqual(state(after.B2),state(before.A2));
    assert.deepEqual([after.C2.formula,after.D2.formula],['B2*3','$B$2']);
    assert.deepEqual(after.B3,before.B3);
  },'插入');
  await range('A2');
  await mutate(cell('A2'),'A2','删除单元格，左移',(before,after)=>{
    assert.deepEqual(state(after.A2),state(before.B2));
    assert.deepEqual([after.B2.formula,after.C2.formula],['A2*3','$A$2']);
  },'删除');
  await mutate(cell('A2'),'A2','插入单元格，下移',(before,after)=>{
    assert.equal(after.A2?.occupied ?? false,false);
    assert.deepEqual(state(after.A3),state(before.A2));
    assert.deepEqual([after.B2.formula,after.C2.formula],['A3*3','$A$3']);
    assert.deepEqual(after.A1,before.A1);
  },'插入');
  await mutate(cell('A2'),'A2','删除单元格，上移',(before,after)=>{
    assert.deepEqual(state(after.A2),state(before.A3));
    assert.deepEqual([after.B2.formula,after.C2.formula],['A2*3','$A$2']);
    assert.deepEqual(after.A1,before.A1);
  },'删除');

  await mutate(row(2),'行 2','插入行',(before,after)=>{
    assert.equal(after.A2?.occupied ?? false,false);
    assert.deepEqual(state(after.A3),state(before.A2));
    assert.deepEqual([after.B3.formula,after.C3.formula],['A3*3','$A$3']);
    assert.deepEqual(after.A1,before.A1);
  });
  await range('A2:XFD2');
  await mutate(row(2),'行 2','删除行',(before,after)=>{
    assert.deepEqual(state(after.A2),state(before.A3));
    assert.deepEqual([after.B2.formula,after.C2.formula],['A2*3','$A$2']);
  },undefined,true);
  await mutate(column(1),'列 A','插入列',(before,after)=>{
    assert.equal(after.A3?.occupied ?? false,false);
    assert.deepEqual(state(after.B3),state(before.A3));
    assert.deepEqual([after.C3.formula,after.D3.formula],['B3*3','$B$3']);
  });
  await range('A1:A1048576');
  await mutate(column(1),'列 A','删除列',(before,after)=>{
    assert.deepEqual(state(after.A3),state(before.B3));
    assert.deepEqual([after.B3.formula,after.C3.formula],['A3*3','$A$3']);
  },undefined,true);
  const changed=await read();
  await shot('xlsx-visual-075-orthogonal-grid-insertions');
  await saveDocument();
  await reopenSavedOffice(fixture,grid);
  const disk=await read();
  for (const ref of ['A1','A2','A3','B3','C3','D3','C4','D4','D8']) assert.deepEqual(state(disk[ref]),state(changed[ref]),ref);
  if (savedChecklistSamples) copyFileSync(join(project,fixture),join(savedChecklistSamples,'xlsx-visual-075-cell-axis-reopened.xlsx'));
  await edit();
  await select('XFD1048576');
  const corner=cell('XFD1048576');
  const cornerPoint=await until(()=>mousePoint(corner),'the sparse worksheet endpoint is reachable');
  await context(corner);
  await caption('XFD1048576');
  const panel='.menu-with-toolbar';
  await until(()=>evaluate('Number(getComputedStyle('+ui(panel)+').opacity) === 1'),'the edge context menu has painted');
  const edge=await evaluate(`(() => {
    const panel=${ui(panel)}.getBoundingClientRect();
    return {left:panel.left,top:panel.top,right:panel.right,bottom:panel.bottom,width:innerWidth,height:innerHeight};
  })()`);
  assert.ok(edge.left>=0 && edge.top>=0 && edge.right<=edge.width && edge.bottom<=edge.height
    && edge.left<cornerPoint.x && edge.top<cornerPoint.y,JSON.stringify({edge,cornerPoint}));
  await shot('xlsx-visual-ui-021-context-menu-at-grid-end');
  await call('Input.dispatchKeyEvent',{type:'keyDown',...escape});
  await call('Input.dispatchKeyEvent',{type:'keyUp',...escape});

  await toggleMax(false);
  await openOffice(protectionFixture,grid);
  await edit();
  await select('B5');
  const protectedState=await status(), protectedCells=await read();
  await context(cell('B5'));
  await caption('工作表受保护');
  assert.ok(await evaluate(ui(action('插入'))+'?.disabled && '+ui(action('删除'))+'?.disabled'));
  await call('Input.dispatchKeyEvent',{type:'keyDown',...escape});
  await call('Input.dispatchKeyEvent',{type:'keyUp',...escape});
  await range('B5');
  assert.equal(await revision(),String(protectedState.revision));
  assert.deepEqual(await read(),protectedCells);
  console.log('XLSX-075 XLSX-UI-021: real context selection, four local shift directions, whole rows/columns, protection, undo/redo and reopen verified.');
}

export async function checkXlsxAxisReorder({activeDocument,call,evaluate,hit,host,openOffice,pressEnter,project,
  reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,toggleMax,ui,until,gridValue}) {
  const id='workbook:sheet:1';
  const wait=(selector,caption)=>until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const view=async args=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),...args})).content;
  const read=async(sheet=id)=>Object.fromEntries((await view({view:'grid',sheet,rowStart:1,rowCount:12,columnStart:1,columnCount:8}))
    .rows.flatMap(row=>row.cells).map(item=>[item.ref,item]));
  const comparison=expected=>until(async()=>JSON.stringify(await read())===JSON.stringify(expected),'the complete cell projection matches history');
  const {range,typed} = selectionChecks({evaluate,ui,until});
  const select=async address=>{
    const revision=String((await status()).revision);
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision === '+JSON.stringify(revision)),'the target grid renders revision '+revision);
    await pressEnter(name,address);
    await typed(address);
  };
  const edit=async()=>{
    if (!await evaluate('Boolean('+ui(name)+')')) await hit('switch the workbook copy to editing','.document-mode[aria-label="编辑"]');
    await wait(name,'the editable workbook is ready');
  };
  const key=async (key,windowsVirtualKeyCode)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
  };
  const payload=item=>[item?.rawValue,item?.textKind,item?.formula,item?.styleId,item?.occupied ?? false];
  async function drag(source,grab,drop,axis,caption,blocked=false) {
    await select(source);
    const start=await evaluate(`(() => {
      const rect=${ui(cell(grab))}.getBoundingClientRect();
      const x=${axis==='column'?'rect.left+2':'rect.left+rect.width/2'};
      const y=${axis==='row'?'rect.top+2':'rect.top+rect.height/2'};
      if (!document.elementFromPoint(x,y)?.closest('td[data-cell="'+${JSON.stringify(grab)}+'"]')) throw Error('the active selection border is obscured');
      return {x,y};
    })()`);
    const end=await evaluate(`(() => {
      const rect=${ui(cell(drop))}.getBoundingClientRect();
      return {x:rect.left+rect.width*${axis==='column' ? .25 : .5},y:rect.top+rect.height*${axis==='row' ? .25 : .5}};
    })()`);
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...start,button:'left',modifiers:8,buttons:1,clickCount:1});
    assert.equal(await evaluate('Boolean('+ui(grid+'[data-range-dragging]')+')'),false);
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...end,button:'left',modifiers:8,buttons:1});
    const line='.worksheet-axis-insertion:not([hidden])[data-axis='+JSON.stringify(axis)+']';
    await wait(line+(blocked?'[data-blocked]':':not([data-blocked])'),'the worksheet displays the '+axis+' insertion line');
    await until(()=>evaluate(ui('.worksheet-entry-status')+'?.textContent.includes('+JSON.stringify(caption)+')'),caption);
    assert.equal(await evaluate('Boolean('+ui(grid+' .worksheet-resize-guide:not([hidden])')+')'),false);
    return async(cancel=false)=>{
      if (cancel) await key('Escape',27);
      await call('Input.dispatchMouseEvent',{type:'mouseReleased',...end,button:'left',modifiers:8,buttons:0,clickCount:1});
      await until(()=>evaluate('!'+ui(line)),'the insertion line clears on release');
    };
  }

  await resize(1660,980);
  await openOffice(fixture,grid);
  await edit();
  const initial=await status(), original=await read();
  const refused=await drag('A2:XFD2','B2','B6','row','放在 6 之前');
  await refused();
  await until(()=>evaluate('document.body.textContent.includes("行列重排会将已有引用拆成多个区域")'),'an existing contiguous reference prevents a destructive split');
  assert.equal((await status()).revision,initial.revision);
  await typed('A2:XFD2');
  await comparison(original);
  const stopped=await drag('A2:XFD3','B2','B7','row','放在 7 之前');
  await shot('xlsx-visual-076-row-insertion-line');
  assert.equal((await status()).revision,initial.revision);
  await stopped(true);
  await typed('A2:XFD3');
  await comparison(original);
  await (await drag('A2:XFD3','B2','B7','row','放在 7 之前'))();
  await range('A5:XFD6');
  const rows=await read();
  assert.equal((await status()).cursor,initial.cursor+1);
  assert.deepEqual(payload(rows.A5),payload(original.A2));
  assert.deepEqual([rows.B5.formula,rows.C5.formula,rows.D5.formula,rows.C6.formula,rows.B6.formula],
    ['A5*3','$A$5','SUM(A5:A6)','"A2"','A6*$A$7']);
  assert.deepEqual(rows.A7,original.A7);
  assert.equal((await read('workbook:sheet:2')).A2.formula,"'Intake calibration'!B5");
  await hit('undo the row reorder',history('撤销'));
  await comparison(original);
  await range('A2:XFD3');
  await hit('redo the row reorder',history('重做'));
  await range('A5:XFD6');
  await comparison(rows);

  const columnPreview=await drag('A1:B1048576','A5','E5','column','放在 E 之前');
  await shot('xlsx-visual-076-column-insertion-line');
  await columnPreview(true);
  await (await drag('A1:B1048576','A5','E5','column','放在 E 之前'))();
  await range('C1:D1048576');
  const columns=await read();
  assert.equal((await status()).cursor,initial.cursor+2);
  assert.deepEqual(payload(columns.C5),payload(rows.A5));
  assert.deepEqual([columns.A5.formula,columns.B5.formula,columns.D5.formula,columns.D6.formula],
    ['$C$5','SUM(C5:C6)','C5*3','C6*$C$7']);
  assert.equal((await read('workbook:sheet:2')).A2.formula,"'Intake calibration'!D5");
  await hit('undo the column reorder',history('撤销'));
  await comparison(rows);
  await hit('redo the column reorder',history('重做'));
  await comparison(columns);
  await saveDocument();
  await reopenSavedOffice(fixture,grid);
  const disk=await read();
  for (const ref of ['A5','B5','C5','D5','C6','D6','C7','E2']) assert.deepEqual(payload(disk[ref]),payload(columns[ref]),ref);
  assert.equal((await read('workbook:sheet:2')).A2.formula,"'Intake calibration'!D5");
  if (savedChecklistSamples) copyFileSync(join(project,fixture),join(savedChecklistSamples,'xlsx-visual-076-reordered-axes-reopened.xlsx'));

  for (const [file,sheet,source,grab,drop,message] of [
    [frozenFixture,'Readings','A2:XFD2','C2','C6','重排范围包含冻结行列'],
    [filteredFixture,'Visible service only','A2:XFD2','B2','B7','重排范围包含筛选区域或表格'],
    [tableFixture,'Review','A4:XFD4','B4','B8','重排范围包含筛选区域或表格'],
  ]) {
    await toggleMax(false);
    await openOffice(file,grid);
    await edit();
    await gridValue(sheet,grab);
    const before=await status();
    await (await drag(source,grab,drop,'row',message,true))();
    assert.equal((await status()).revision,before.revision);
    await typed(source);
  }
  console.log('XLSX-076: whole rows and columns reordered with native formulas, styles, report links and history retained. Frozen, filtered, table and split-reference moves rejected.');
}
