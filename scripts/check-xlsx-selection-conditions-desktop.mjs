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

const fixture = 'xlsx-06-frozen-panes-merged-grid.xlsx';
export const xlsxSelectionConditionFixtures = [fixture];
const grid = '.worksheet-grid:not([hidden])';
const name = '.worksheet-formula > input:first-child';
const formula = '.worksheet-formula-editing .worksheet-formula-input';
const summary = '.worksheet-summary:not([hidden])';
const cell = ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
const menu = caption=>'[role^="menuitem"][aria-label='+JSON.stringify(caption)+']';

export async function checkXlsxSelectionConditions({activeDocument,call,evaluate,gridValue,hit,host,mouseClick,mousePoint,openOffice,
  pressEnter,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until,waitForForm}) {
  const wait = (selector,label)=>until(()=>evaluate('Boolean('+ui(selector)+')'),label);
  const status = async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const raw = async()=>{
    const view = await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:'workbook:sheet:1',
      rowStart:9,rowCount:9,columnStart:4,columnCount:5});
    return Object.fromEntries(view.content.rows.flatMap(row=>row.cells).map(cell=>[cell.ref,cell]));
  };
  const selection = value=>until(()=>evaluate(ui(name)+'?.value === '+JSON.stringify(value)),'worksheet selects '+value);
  const choose = async value=>{
    const revision = String((await status()).revision);
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision === '+JSON.stringify(revision)),'the worksheet revision is current');
    await pressEnter(name,value);
    await selection(value);
  };
  const key = async (key,windowsVirtualKeyCode,modifiers=0)=>{
    const code = key.length===1 ? 'Key'+key.toUpperCase() : key;
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code,windowsVirtualKeyCode,modifiers});
  };
  const stats = async expected=>{
    for (const [metric,value] of Object.entries(expected)) await wait(summary+' [data-summary='+JSON.stringify(metric)+'][data-value='+JSON.stringify(String(value))+']',
      'statistics show '+metric+' '+value);
  };
  async function goTo(label) {
    await mouseClick('.worksheet-display');
    await wait(menu('定位条件')+':not(:disabled)','open the native worksheet selection criteria');
    await mouseClick(menu('定位条件'));
    await wait(menu(label)+':not(:disabled)',label);
    await mouseClick(menu(label));
  }
  const history = label=>hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:not(:disabled)');

  await resize(1630,980);
  await openOffice(fixture,grid);
  await hit('edit the real worksheet with hidden rows','.document-mode[aria-label="编辑"]');
  await wait(formula,'native worksheet editing is available');
  await choose('D12:D15');
  await wait(summary+' [data-summary="sum"]','visible statistics ready');
  await evaluate("document.querySelector('.worksheet-summary').dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,clientX:700,clientY:500}))");
  await hit('include hidden cells before checking full selection',menu('只统计可见单元格'));
  await evaluate("document.querySelector('.worksheet-summary').dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,clientX:700,clientY:500}))");
  await hit('show the number count',menu('数值计数')+'[aria-checked="false"]');
  await stats({numeric:4,count:4,sum:210,average:52.5});
  await choose('D12,D15');
  await stats({numeric:2,count:2,sum:105,average:52.5});
  const at = await mousePoint(summary+' [data-summary="sum"]');
  for (const [type,buttons] of [['mousePressed',2],['mouseReleased',0]]) {
    await call('Input.dispatchMouseEvent',{type,...at,button:'right',buttons,clickCount:1});
  }
  await hit('hide the current Sum field',menu('求和')+'[aria-checked="true"]');
  await until(()=>evaluate('!'+ui(summary+' [data-summary="sum"]')),'sum is removed from the current summary');
  await stats({numeric:2,count:2,average:52.5});
  await shot('xlsx-visual-030-disjoint-statistics-settings');
  await mouseClick('.worksheet-display');
  await hit('open the saved statistic preferences',menu('选区统计显示项'));
  await hit('restore Sum to the selection statistics',menu('求和')+'[aria-checked="false"]');
  await stats({numeric:2,count:2,sum:105,average:52.5});
  const beforeInvalid = await status();
  await pressEnter(name,'XFE1048577');
  await until(()=>evaluate(ui('#notice')+'?.textContent.includes("找不到该单元格地址")'),'invalid address displays a useful error');
  await selection('D12,D15');
  assert.equal((await status()).revision,beforeInvalid.revision);

  for (const [ref,value,shown] of [['H10','=D4+1','44'],['H12','=D5+1','45']]) {
    await choose(ref);
    await pressEnter(formula,value);
    await gridValue('Readings',ref,shown);
  }
  await choose('H9:H12');
  assert.equal(await evaluate('document.querySelectorAll(".worksheet-display").length'),1,
    'the workbook has exactly one active display menu after multiple native writes');
  await goTo('公式');
  try { await selection('H10,H12') }
  catch (error) {
    const planned = await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'selection-locate',
      sheet:'workbook:sheet:1',ranges:['H9:H12'],mode:'formulas'});
    throw new Error(error.message+' · '+JSON.stringify({plan:planned.content?.ranges,
      projectionKeys:Object.keys(planned.content ?? {}),range:await evaluate(ui(name)+'?.value'),mode:await evaluate(ui(grid)+'?.dataset.entryMode'),
      focused:await evaluate('document.activeElement?.className'),notice:await evaluate(ui('#notice')+'?.textContent')}),{cause:error});
  }
  await stats({numeric:2,count:2,sum:89,average:44.5});
  await choose('H9:H12');
  await goTo('空白单元格');
  await selection('H9,H11');
  await choose('H9:H12');
  const beforeMatch = await status();
  await goTo('常量');
  await until(()=>evaluate(ui('#notice')+'?.textContent.includes("没有匹配的单元格")'),'no match preserves the current range and explains the result');
  await selection('H9:H12');
  assert.equal((await status()).revision,beforeMatch.revision);
  await shot('xlsx-visual-029-selection-condition-no-match');
  console.log('XLSX-029 XLSX-030: formula, blank, constant and empty match selections, hidden-row totals and disjoint numerical statistics checked.');
  await choose('D12:D16');
  await goTo('常量');
  await selection('D12:D16');
  await goTo('仅选可见单元格');
  await selection('D12,D16');
  for (const ref of ['D13','D14','D15']) assert.equal(await evaluate('Boolean('+ui(cell(ref))+')'),false);
  await key('c',67,process.platform==='darwin'?4:2);
  await until(()=>evaluate('navigator.clipboard.readText().then(value=>value==="51\\n55")'),'a copy contains the visible rows in their logical order');
  await shot('xlsx-visual-031-visible-only-selection');
  const before = await raw();
  const neighbors = ['D13','D14','D15','H10','H12','E15'];
  await hit('open the home commands for the disjoint visible selection','.document-ribbon-tabs [role=tab][aria-label="开始"]');
  await evaluate('navigator.clipboard.writeText("81\\n85")');
  await mouseClick('.document-ribbon button[aria-label="选择性粘贴"]');
  await mouseClick(menu('仅向可见格粘贴值'));
  await gridValue('Readings','D12','81');
  await gridValue('Readings','D16','85');
  const pasted = await raw();
  for (const ref of neighbors) assert.deepEqual(pasted[ref],before[ref]);
  await history('撤销');
  await gridValue('Readings','D12','51');
  await gridValue('Readings','D16','55');
  await history('重做');
  await gridValue('Readings','D16','85');
  await history('撤销');
  await gridValue('Readings','D16','55');
  await selection('D12,D16');
  await hit('fill the visible selection with a native sequence','.document-ribbon button[aria-label="填充序列"]:not(:disabled)');
  await until(()=>evaluate(ui('.form-popover select[aria-label="填充范围"]')+'?.value === "visible"'),'fill identifies the visible-only selection scope');
  await evaluate(ui('.form-popover form')+'.requestSubmit()');
  await waitForForm();
  await gridValue('Readings','D16','52');
  const filled = await raw();
  for (const ref of neighbors) assert.deepEqual(filled[ref],before[ref]);
  await history('撤销');
  await gridValue('Readings','D16','55');
  await history('重做');
  await gridValue('Readings','D16','52');
  await mouseClick(cell('D12'));
  await choose('D12:D16');
  await goTo('仅选可见单元格');
  await selection('D12,D16');
  await key('Delete',46);
  await gridValue('Readings','D12','');
  await gridValue('Readings','D16','');
  const after = await raw();
  for (const ref of neighbors) assert.deepEqual(after[ref],before[ref]);
  await history('撤销');
  await gridValue('Readings','D12','51');
  await gridValue('Readings','D16','52');
  assert.deepEqual(await raw(),filled);
  await history('重做');
  await gridValue('Readings','D12','');
  await saveDocument();
  await reopenSavedOffice(fixture,grid);
  await gridValue('Readings','D12','');
  const restored = await raw();
  const state = cell=>[cell?.rawValue,cell?.textKind,cell?.formula,cell?.styleId ?? '0'];
  for (const ref of ['D12','D16',...neighbors]) assert.deepEqual(state(restored[ref]),state(after[ref]),ref);
  if (savedChecklistSamples) copyFileSync(join(project,fixture),join(savedChecklistSamples,'xlsx-visual-031-visible-delete-reopened.xlsx'));
  console.log('XLSX-031: visible-only copy, paste, fill and deletion preserved hidden rows, with history and reopened types checked.');
}
