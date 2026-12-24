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
import {copyFileSync} from 'node:fs';
import {join} from 'node:path';

const fixture='xlsx-75-native-smart-fill-examples.xlsx';
export const xlsxSmartFillFixtures=[fixture];
const grid='.worksheet-grid:not([hidden])';
const names='.worksheet-formula-editing > input:first-child';
const pane='.sheet-smart-fill-dialog[open]';
const button=caption=>pane+' button[aria-label='+JSON.stringify(caption)+']';
const proposal=ref=>pane+' [data-sheet-smart-fill-cell='+JSON.stringify(ref)+'] > span';
const cell=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';

export async function checkXlsxSmartFill({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,hit,resize,
  project,savedChecklistSamples,host,call,pressEnter,mouseClick,ui,passed}) {
  const wait=(selector,caption)=>until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const present=(ref,value)=>until(()=>evaluate(ui(cell(ref))+'?.textContent.trim() === '+JSON.stringify(value)),ref+' renders '+value);
  const history = label=>hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  const status=(value,count)=>until(()=>evaluate(`(() => {
    const part=${ui(pane+' .sheet-find-status')};
    return part?.dataset.smartFillStatus===${JSON.stringify(value)} && part.dataset.smartFillCount===${JSON.stringify(String(count))};
  })()`),value+' smart fill workbook projection');
  const propose=(ref,value)=>until(()=>evaluate(ui(proposal(ref))+'?.textContent === '+JSON.stringify(value)),ref+' proposes '+value);
  const native=async()=>{
    const value=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:'workbook:sheet:1',
      rowStart:1,columnStart:1,rowCount:11,columnCount:5});
    return Object.fromEntries(value.content.rows.flatMap(row=>row.cells.map(cell=>[cell.ref,cell])));
  };
  async function select(ref) {
    await until(()=>evaluate(`new Promise(resolve=>{
      const selector=${JSON.stringify(names)};
      const entry=document.querySelector(selector);
      requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(entry?.isConnected
        && entry===document.querySelector(selector) && entry.getBoundingClientRect().width>0)));
    })`),'the editable name box is attached and laid out');
    await pressEnter(names,ref);
    await wait(cell(ref.split(':')[0])+'.worksheet-active-cell','selected worksheet range '+ref);
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  }
  async function shortcut() {
    const key='e', modifiers=2;
    await call('Input.dispatchKeyEvent',{type:'rawKeyDown',key,code:'KeyE',modifiers,windowsVirtualKeyCode:69});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key,code:'KeyE',modifiers});
    await wait(pane,'example-based smart fill preview opened');
  }

  await resize(1720,1000);
  await openOffice(fixture,grid);
  await present('A2','Avery Reed');
  await hit('enter worksheet edit mode','.document-mode[aria-label="编辑"]');
  await wait(names,'worksheet formula tools are ready');

  await select('B8:B10');
  await shortcut();
  await status('suggested',2);
  await propose('B9','Morgan');await propose('B10','Kiran');
  await present('B9','');await shot('fill-ambiguous');
  await mouseClick(button('接受填充'));
  await present('B9','Morgan');await present('B10','Kiran');await shot('fill-first-word');
  await history('撤销');await present('B9','');await present('B10','');
  await select('G2:G5');await shortcut();await status('examples',0);
  assert.equal(await evaluate(ui(button('接受填充'))+'.disabled'),true);
  await shot('fill-missing');await mouseClick(button('关闭'));

  await select('B2:B5');
  await shortcut();
  await status('ready',2);
  await propose('B4','Kiran');
  await propose('B5','Riley');
  assert.ok(!(await native()).B4.occupied);
  await shot('xlsx-75-example-extraction-preview-before-write');
  await mouseClick(button('取消'));
  await present('B4','');
  assert.ok(!(await native()).B4.occupied);

  await select('B2:B5');
  await shortcut();
  await status('ready',2);
  await mouseClick(button('接受填充'));
  await present('B4','Kiran');
  await present('B5','Riley');
  await present('B3','Morgan');
  await history('撤销');
  await present('B4','');
  await present('B5','');
  await history('重做');
  await present('B4','Kiran');
  await present('B5','Riley');

  await select('E2:E5');
  await mouseClick('.document-ribbon [role="tab"][aria-label="数据"]');
  await wait('.document-ribbon button[aria-label="智能填充"]','smart fill command on the Data ribbon');
  await mouseClick('.document-ribbon button[aria-label="填充"]');
  const entry='[role=menuitem][aria-label="智能填充"]';
  await wait(entry,'fill menu entry');
  assert.match(await evaluate(ui(entry)+'.textContent'),/⌘E/u);
  await mouseClick(entry);
  await status('ready',2);
  await propose('E4','West - E11');
  await propose('E5','East - F12');
  assert.ok(!(await native()).E5.occupied);
  await shot('xlsx-75-joined-dispatch-labels-preview');
  await mouseClick(button('接受填充'));
  await present('E4','West - E11');
  await present('E5','East - F12');
  await history('撤销');
  await present('E4','');
  await present('E5','');
  await history('重做');
  await present('E4','West - E11');
  await present('E5','East - F12');
  await saveDocument();
  await reopenSavedOffice(fixture,grid);
  await present('B5','Riley');
  await present('E5','East - F12');
  const reopened=await native();
  assert.equal(reopened.B5.style.backgroundColor.toLowerCase(),'#ddefd8');
  assert.equal(reopened.E4.style.backgroundColor.toLowerCase(),'#ddeffc');
  assert.equal(reopened.E2.value,'North - C09');
  assert.ok(!reopened.B9?.occupied);
  if(savedChecklistSamples) copyFileSync(join(project,fixture),join(savedChecklistSamples,'xlsx75-smart-fill-preview-reopened.xlsx'));
  await shot('xlsx-75-accepted-native-smart-fill-reopened');
  passed('XLSX-E075');
}
