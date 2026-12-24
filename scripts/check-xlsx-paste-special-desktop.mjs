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

const fixture = 'xlsx-57-retention-native-clipboard.xlsx';
export const xlsxPasteSpecialFixtures = [fixture];
const grid = '.worksheet-grid:not([hidden])';
const name = '.worksheet-formula-editing > input:first-child';
const formula = '.worksheet-formula-editing .worksheet-formula-input';
const ribbon = caption => '.document-ribbon button[aria-label='+JSON.stringify(caption)+']';
const dialog = '.worksheet-paste-special[open]';
const mode = value => dialog+' input[name="mode"][value='+JSON.stringify(value)+']';
const operation = value => dialog+' input[name="operation"][value='+JSON.stringify(value)+']';
const flag = value => dialog+' input[name='+JSON.stringify(value)+']';
const apply = dialog+' button[type="submit"]';
const outline = state => grid+' .worksheet-copy-outline[data-sheet-copy='+JSON.stringify(state)+']';
const sheet = 'Calibration intake';

export async function checkXlsxPasteSpecial({activeDocument,call,evaluate,gridValue,hit,host,mouseClick,mousePoint,openOffice,pressEnter,
  project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,toggleMax,ui,until}) {
  const wait = (selector,label)=>until(()=>evaluate('Boolean('+ui(selector)+')'),label);
  const key = async (key,windowsVirtualKeyCode,modifiers=0,code=key)=>{
    await call('Input.dispatchKeyEvent',{type:'keyDown',key,code,windowsVirtualKeyCode,modifiers});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key,code,windowsVirtualKeyCode,modifiers});
  };
  const status = async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const read = async()=>{
    const result = await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:'workbook:sheet:1',
      rowStart:1,rowCount:8,columnStart:1,columnCount:13});
    return Object.fromEntries(result.content.rows.flatMap(row=>row.cells).map(cell=>[cell.ref,cell]));
  };
  const choose = async ref=>{
    const revision = String((await status()).revision);
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision === '+JSON.stringify(revision)),'the native grid reflects revision '+revision);
    await pressEnter(name,ref);
    await until(()=>evaluate(ui(name)+'?.value === '+JSON.stringify(ref.split(':')[0])),'select '+ref);
    if(ref.includes(':')){
      const last=ref.split(':')[1];
      await wait(grid+' td[data-cell="'+last+'"][aria-selected="true"]','the range includes '+last);
    }
    // The copy outline paints synchronously. The ribbon refreshes from the
    // new selection and cut state on the following animation frame.
    await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  };
  const copy = async ref=>{
    await choose(ref);
    await mouseClick(ribbon('复制选区'));
    await wait(outline('copy'),'the committed native copy source is shown');
  };
  const open = async()=>{
    await mouseClick(ribbon('选择性粘贴'));
    const settings = '[role=menuitem][aria-label="选择性粘贴设置…"]';
    await wait(settings,'the native Paste Special settings are available');
    await mouseClick(settings);
    await wait(dialog,'Paste Special opened as a modal');
  };
  const closed = () => until(()=>evaluate('!'+ui(dialog)),'Paste Special closes');
  const history = label => hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  const preview = value => until(()=>evaluate(ui(dialog+' output')+'?.value.includes('+JSON.stringify(value)+')'),'preview '+value);
  const unchanged = async (initial,expected)=>until(async()=>JSON.stringify(await read())===JSON.stringify(initial),expected);

  await resize(1580,960);
  await openOffice(fixture,grid);
  await hit('enable edits for the native copy','.document-mode[aria-label="编辑"]');
  await wait(formula,'worksheet edit mode ready');
  await choose('F5');
  await pressEnter(formula,'=A2+B3');
  await gridValue(sheet,'F5','19');
  // Make the difference between the one-off formula action and Paste all
  // observable even when both would insert the same translated formula.
  await choose('F5');
  await mouseClick(ribbon('加粗')+':not(:disabled)');
  await until(async()=>Number((await read()).F5?.style?.fontWeight)===700,'the formula source has an authored format');
  const initial = await read();

  await copy('B2:B4');
  await choose('D5:E5');
  const before = await status();
  await open();
  await preview('粘贴尺寸与选区不同');
  assert.ok(await evaluate(ui(apply)+'.disabled'));
  assert.ok(await evaluate(ui(operation('add'))+'.matches(":disabled")'));
  for (let index=0;index<8;index++) {
    await key('Tab',9);
    assert.ok(await evaluate(ui(dialog)+'.contains(document.activeElement)'));
  }
  await key('Escape',27);
  await closed();
  await wait(outline('copy'),'cancellation keeps the native copy source visible');
  assert.equal((await status()).revision,before.revision);
  assert.deepEqual(await read(),initial);

  await choose('D5');
  await open();
  await preview(sheet+'!D5:D7');
  await mouseClick(mode('values'));
  await mouseClick(operation('add'));
  await mouseClick(flag('skip-blanks'));
  await mouseClick(flag('transpose'));
  await preview(sheet+'!D5:F5');
  assert.ok(await evaluate(ui(dialog)+'.textContent.includes("12 + 3 = 15")'));
  await shot('xlsx-visual-066-paste-special-options');
  await hit('apply the approved arithmetical paste',apply+':not(:disabled)');
  await closed();
  await gridValue(sheet,'D5','21');
  await gridValue(sheet,'E5','1014');
  await until(()=>evaluate(ui(name)+'?.value === "D5:F5"'),'the selection follows the transposed target');
  const added = await read();
  assert.equal((await status()).cursor,before.cursor+1);
  assert.deepEqual([added.D5.rawValue,added.E5.rawValue,added.D5.textKind,added.E5.textKind],['21','1014','number','number']);
  for (const ref of ['D5','E5']) assert.deepEqual(added[ref].style,initial[ref].style);
  assert.deepEqual(Object.fromEntries(Object.entries(added).filter(([ref])=>ref!=='D5'&&ref!=='E5')),
    Object.fromEntries(Object.entries(initial).filter(([ref])=>ref!=='D5'&&ref!=='E5')));
  await history('撤销');
  await unchanged(initial,'one undo restores the entire pasted range');
  await history('重做');
  await unchanged(added,'one redo restores the sum and the skipped formula stays intact');

  for (const [op,expected] of [['subtract',9],['multiply',108],['divide',9]]) {
    await copy('B2');
    await choose('D5');
    const prior = await status();
    await open();
    await mouseClick(mode('values'));
    await mouseClick(operation(op));
    await hit('apply '+op,apply+':not(:disabled)');
    await gridValue(sheet,'D5',String(expected));
    assert.equal((await status()).cursor,prior.cursor+1);
  }
  await evaluate('navigator.clipboard.writeText("0")');
  await choose('M2');
  await open();
  assert.ok(await evaluate(ui(mode('formats'))+'.disabled'));
  assert.ok(await evaluate(ui(mode('values'))+'.checked'));
  await mouseClick(operation('divide'));
  await hit('apply a zero divisor from the text clipboard',apply+':not(:disabled)');
  try { await gridValue(sheet,'M2','#DIV/0!') }
  catch (error) {
    throw new Error(error.message+' · '+JSON.stringify({native:(await read()).M2,notice:await evaluate(ui('#notice')+'?.textContent'),
      rendered:await evaluate(ui(grid+' td[data-cell="M2"]')+'?.textContent'),
      copiedZero:await evaluate('navigator.clipboard.readText().then(value=>value==="0")')}),{cause:error});
  }
  const final = await read();
  assert.equal(final.M2.textKind,'error');
  assert.equal(final.F5.formula,'A2+B3');
  assert.equal(final.F5.rawValue,'19');
  assert.deepEqual(final.B2,initial.B2);
  await history('撤销');
  await gridValue(sheet,'M2','');
  await history('重做');
  await gridValue(sheet,'M2','#DIV/0!');

  await choose('D5:F5');
  await until(()=>evaluate(ui(name)+'?.value === "D5" && '+ui(formula)+'?.value === "9"'),
    'the named range starts with D5 as its active point');
  await key('Tab',9);
  await key('Tab',9);
  await until(()=>evaluate(ui(name)+'?.value === "F5" && '+ui(formula)+'?.value === "=A2+B3"'),
    'two tabs reach F5 and display its formula inside the range');
  await key('Tab',9);
  await until(()=>evaluate(ui(name)+'?.value === "D5" && '+ui(formula)+'?.value === "9"'),
    'Tab wraps to D5 and updates the active value without changing the range');
  assert.equal(await evaluate('document.querySelectorAll(".worksheet-grid td[aria-selected=true]").length'),3);
  await key('Tab',9);
  await key('Tab',9);
  await until(()=>evaluate(ui(name)+'?.value === "F5" && '+ui(formula)+'?.value === "=A2+B3"'),
    'moving the active point to F5 updates the formula bar and retains the entire selected row');
  assert.equal(await evaluate('document.querySelectorAll(".worksheet-grid td[aria-selected=true]").length'),3);
  await copy('F5');
  await choose('J7,L7');
  const split = '.sheet-paste-split';
  const arrow = split+' button[aria-haspopup="menu"]';
  const primary = split+' > button:first-child';
  const disabledState = await status();
  await until(()=>evaluate(ui(primary)+'?.disabled && '+ui(arrow)+'?.disabled === false'),
    'a disjoint target disables the paste action independently of its menu');
  await key('v',86,4,'KeyV');
  await until(()=>evaluate(ui('#notice')+'?.textContent.includes("连续区域")'),
    'ordinary keyboard paste explains the disjoint destination boundary');
  assert.equal((await status()).revision,disabledState.revision);
  assert.deepEqual(await read(),final);
  console.log('XLSX-026: active cells display their value or formula without changing the range, and noncontiguous paste is rejected without writing.');

  await choose('J7');
  const splitOptions = await until(async()=>{
    const at = await mousePoint(arrow);
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...at});
    return await evaluate(ui(arrow)+'?.matches(":hover") && !'+ui(primary)+'?.matches(":hover")') ? at : undefined;
  },'the paste options half is hovered independently after the current ribbon paints');
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...splitOptions,button:'left',buttons:1,clickCount:1});
  assert.ok(await evaluate(ui(arrow)+'?.matches(":active") && !'+ui(primary)+'?.matches(":active")'));
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...splitOptions,button:'left',clickCount:1});
  const formulas = '[role=menuitem][aria-label="仅公式"]';
  await wait(formulas,'the arrow only opens the paste options');
  assert.equal((await status()).revision,disabledState.revision);
  assert.equal(await evaluate(ui(arrow)+'?.getAttribute("aria-expanded")'),'true');
  await key('Escape',27);
  await until(()=>evaluate('!'+ui(formulas)+' && document.activeElement === '+ui(arrow)+' && '+ui(arrow)+'?.getAttribute("aria-expanded") === "false"'),
    'Escape closes the options and restores focus to the arrow');
  await mouseClick(arrow);
  await wait(formulas,'the paste options reopen after Escape');
  await mouseClick(formulas);
  await until(async()=>(await read()).J7?.formula==='E4+F5','the option writes the translated formula once');
  assert.notEqual((await read()).J7.style?.fontWeight,700,'formulas only leaves the destination unformatted');
  assert.equal((await status()).cursor,disabledState.cursor+1);
  await wait(primary+'[aria-label="粘贴"]:not(:disabled)','the main button still offers a complete paste after a one-off formula paste');
  await copy('F5');
  await choose('L7');
  const beforeRepeat = await status();
  await mouseClick(primary);
  await until(async()=>(await read()).L7?.formula==='G4+H5','the primary button pastes the translated formula without opening a menu');
  assert.equal((await read()).L7.style.fontWeight,700,'the main button also transfers the source format');
  assert.equal((await status()).cursor,beforeRepeat.cursor+1);
  assert.ok(await evaluate('!'+ui(formulas)));
  const repeated = await read();
  await history('撤销');
  await until(async()=>!(await read()).L7?.formula,'undo restores only the second formula destination');
  await history('重做');
  await unchanged(repeated,'redo restores the last paste formula and its cached result');
  await shot('xlsx-visual-ui-015-paste-split');

  await choose('A6:B6');
  await mouseClick(ribbon('剪切选区'));
  await wait(outline('cut'),'the cut source remains in place');
  await choose('J6');
  const cutState=await status();
  await mouseClick(arrow);
  await wait('[role=menuitem][aria-label="全部"]:not(:disabled)','a cut allows a complete move');
  await shot('xlsx-visual-066-cut-options');
  for(const caption of ['仅数值','仅公式','仅格式','转置','选择性粘贴设置…']){
    await wait('[role=menuitem][aria-label='+JSON.stringify(caption)+']:disabled','cut disables '+caption);
  }
  assert.equal(await evaluate('Boolean('+ui(dialog)+')'),false);
  await key('Escape',27);
  await until(()=>evaluate('!'+ui(formulas)+' && document.activeElement === '+ui(arrow)),'closing the cut menu restores the arrow focus');
  await wait(outline('cut'),'closing the options preserves the cut state');
  assert.equal((await status()).revision,cutState.revision);
  assert.deepEqual(await read(),repeated);
  await saveDocument();
  await reopenSavedOffice(fixture,grid);
  await gridValue(sheet,'F5','19');
  await gridValue(sheet,'M2','#DIV/0!');
  const stored = data=>Object.fromEntries(Object.entries(data).map(([ref,cell])=>[
    ref,[cell.rawValue ?? cell.value,cell.textKind,cell.formula,cell.styleId ?? '0',cell.style?.numberFormat ?? 'General'],
  ]));
  assert.deepEqual(stored(await read()),stored(repeated));
  if (savedChecklistSamples) copyFileSync(join(project,fixture),join(savedChecklistSamples,'xlsx-visual-066-paste-special-reopened.xlsx'));
  await shot('xlsx-visual-066-paste-special-reopened');
  await toggleMax(false);
  console.log('XLSX-026 XLSX-UI-015: in-range active point, independent split hover/press and disablement, options focus, one-off formula and default full pastes, one-step history and native reopen checked.');
  console.log('XLSX-066: modal focus, preview, four operations, transpose, skipped blank, copy cancellation and cut menu restrictions, undo/redo and reopening verified.');
}
