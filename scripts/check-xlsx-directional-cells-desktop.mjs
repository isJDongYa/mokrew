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
import {copyFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';

const fixture='xlsx-103-native-directional-cells.xlsx';
export const xlsxDirectionalCellFixtures=[fixture];
const grid='.worksheet-grid:not([hidden])';
const nameBox='.worksheet-formula-editing > input:first-child';
const cell=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
const tab=name=>'.worksheet-tab[aria-label='+JSON.stringify(name)+']';
const shifts='.document-ribbon button[aria-label="插入与删除"]';
const item=name=>'[role=menuitem][aria-label='+JSON.stringify(name)+']';

export async function checkXlsxDirectionalCells({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,hit,resize,
  project,savedChecklistSamples,host,pressEnter,mouseClick,ui,passed}) {
  const wait=(selector,caption)=>until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const visible=(ref,value)=>until(()=>evaluate(ui(cell(ref))+'?.textContent.trim() === '+JSON.stringify(value)),ref+' renders '+value);
  async function select(ref) {
    await until(()=>evaluate(`new Promise(resolve=>{
      const selector=${JSON.stringify(nameBox)};
      const entry=document.querySelector(selector);
      requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(entry?.isConnected
        && entry===document.querySelector(selector) && entry.getBoundingClientRect().width>0)));
    })`),'editable name box is attached and laid out');
    await pressEnter(nameBox,ref);
    await wait(cell(ref.split(':')[0])+'.worksheet-active-cell','worksheet range '+ref+' selected');
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  }
  async function clickReady(selector,caption) {
    await until(()=>evaluate(`new Promise(resolve=>{
      const entry=${ui(selector)};
      requestAnimationFrame(()=>requestAnimationFrame(()=>{
        if (!entry?.isConnected || entry!==${ui(selector)} || entry.closest('.menu')?.getAnimations().some(item=>item.playState==='running')) {
          resolve(false);
          return;
        }
        const bounds=entry.getBoundingClientRect();
        const pointer=document.elementFromPoint(bounds.left+bounds.width/2,bounds.top+bounds.height/2);
        resolve(!!pointer && entry.contains(pointer));
      }));
    })`),caption+' receives pointer input');
    await mouseClick(selector);
  }
  async function showSheet(name) {
    await clickReady(tab(name),name+' tab');
    await wait(tab(name)+'[aria-selected=true]',name+' selected');
  }
  async function shift(range,action,capture) {
    await select(range);
    await clickReady(shifts,'insert and delete ribbon choices');
    if (capture) {
      await wait(item(action),'all directional choices are visible');
      await until(()=>evaluate(`(() => { const panel=${ui(item(action))}?.closest('.menu'); return !!panel && Number(getComputedStyle(panel).opacity)===1 })()`),
        'direction choices have painted');
      await shot(capture);
    }
    await clickReady(item(action),action);
  }
  const formulas=async(sheet)=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet,
    rowStart:2,columnStart:1,rowCount:8,columnCount:9})).content.rows.flatMap(row=>row.cells).filter(c=>c.formula);

  await resize(1740,1000);
  await openOffice(fixture,grid);
  await visible('B3','10.0 kPa');
  await hit('enter worksheet edit mode','.document-mode[aria-label="编辑"]');
  await wait(nameBox,'formula bar and native ribbon mounted');
  await shift('B3:C3','插入单元格，右移','xlsx-103-directional-cell-commands');
  await visible('B3','');
  await visible('D3','10.0 kPa');
  await visible('G3','60');
  await visible('C4','200');
  const style=await evaluate('getComputedStyle('+ui(cell('D3'))+').backgroundColor');
  assert.equal(style,'rgb(219, 239, 207)');
  await shot('xlsx-103-after-shift-right');
  await shift('E3','删除单元格，左移');
  await visible('E3','30');
  await visible('F3','40');
  await visible('G3','#REF!');
  await visible('C4','200');

  await showSheet('Vertical shifts');
  await visible('B5','6.00 m');
  await shift('B4:B5','插入单元格，下移');
  await visible('B4','');
  await visible('B6','4');
  await visible('B7','6.00 m');
  await visible('B8','12');
  await visible('C5','300');
  await visible('D3','612');
  await shot('xlsx-103-after-shift-down');
  await shift('B3:B4','删除单元格，上移');
  await visible('B3','');
  await visible('B5','6.00 m');
  await visible('B6','10');
  await visible('D3','610');
  await showSheet('Shift checks');
  await visible('A2','10');
  await visible('B2','#REF!');
  await visible('C2','610');
  await saveDocument();
  const saved=join(project,fixture);
  const parts=unzipSync(readFileSync(saved));
  assert.match(Buffer.from(parts['xl/worksheets/sheet1.xml']).toString(),/r="F3"[^>]*>\s*<(?:\w+:)?f>SUM\(D3:E3\)<\//u);
  assert.match(Buffer.from(parts['xl/worksheets/sheet2.xml']).toString(),/r="B6"[^>]*>\s*<(?:\w+:)?f>SUM\(B3:B5\)<\//u);
  await reopenSavedOffice(fixture,grid);
  await showSheet('Horizontal shifts');
  await visible('D3','10.0 kPa');
  await visible('F3','40');
  await visible('G3','#REF!');
  assert.equal((await formulas('workbook:sheet:1')).find(row=>row.ref==='F3').formula,'SUM(D3:E3)');
  await showSheet('Vertical shifts');
  await visible('B5','6.00 m');
  await visible('B6','10');
  await visible('C5','300');
  await visible('D3','610');
  await shot('xlsx-103-native-directional-cells-reopened');
  if(savedChecklistSamples) copyFileSync(saved,join(savedChecklistSamples,'xlsx103-native-directional-cells-reopened.xlsx'));
  passed('XLSX-E121','XLSX-E122');
}
