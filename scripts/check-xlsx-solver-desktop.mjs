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
import {whatIfButton} from './check-xlsx-what-if-actions.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const filename='xlsx-123-native-solver.xlsx';
export const xlsxSolverFixtures=[filename];
const sheet='Capacity plan';
const grid='.worksheet-grid:not([hidden])';
const dialog='.sheet-solver[role=dialog]';
const button=caption=>dialog+' button[aria-label='+JSON.stringify(caption)+']';
const field=caption=>dialog+' :is(input,select)[aria-label='+JSON.stringify(caption)+']';
const solve=button('求解并预览');
const apply=button('应用所选解');
const selected=field('选择此解');
const selection=dialog+' .sheet-solver-choice';
const constraint=(index,selector)=>`${dialog} .sheet-solver-constraint:nth-child(${index}) ${selector}`;
const planCell=(address,column)=>`${dialog} [data-solver-cell="${address}"] ${column}`;

export async function checkXlsxSolver({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,hit,resize,
  project,savedChecklistSamples,host,mouseClick,ui,gridValue,passed}) {
  const wait=(selector,caption)=>until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const visible=(ref,value)=>gridValue(sheet,ref,value);
  async function clickReady(selector,caption) {
    await until(()=>evaluate(`new Promise(resolve=>{
      const item=${ui(selector)};
      requestAnimationFrame(()=>requestAnimationFrame(()=>{
        if (!item?.isConnected || item!==${ui(selector)}) { resolve(false); return; }
        const rect=item.getBoundingClientRect();
        const target=document.elementFromPoint(rect.left+rect.width/2,rect.top+rect.height/2);
        resolve(Boolean(target && item.contains(target)));
      }));
    })`),caption+' receives pointer input');
    await mouseClick(selector);
  }
  async function set(selector,value) {
    await wait(selector,'readable field '+selector);
    await evaluate(`(() => {
      const control=${ui(selector)};
      control.value=${JSON.stringify(value)};
      control.dispatchEvent(new Event('input',{bubbles:true}));
      control.dispatchEvent(new Event('change',{bubbles:true}));
    })()`);
  }
  async function open() {
    await hit('activate editable worksheet','.document-mode[aria-label="编辑"]');
    await clickReady('.document-ribbon [role=tab][aria-label="数据"]','open the Data ribbon');
    await whatIfButton({evaluate,ui,until,mouseClick},'规划求解');
    await wait(dialog,'editable Solver model');
    await set(field('目标公式单元格'),'D8');
    await set(field('可变单元格'),'B4:C4');
  }
  async function add(index,left,op,right) {
    if (index>1) await clickReady(button('添加约束'),'add a constraint row');
    await set(constraint(index,'input:first-child'),left);
    await set(constraint(index,'select'),op);
    if (right!==undefined) await set(constraint(index,'input:nth-child(3)'),right);
  }
  async function preview(status) {
    await clickReady(solve+':not(:disabled)','solve workbook without editing it');
    await wait(`${dialog} [data-solver-status="${status}"]`,`${status} Solver result`);
  }
  async function matches(selector,expected,caption) {
    await until(()=>evaluate(`${ui(selector)}?.textContent.trim() === ${JSON.stringify(expected)}`),caption);
  }
  async function regularModel() {
    await add(1,'D9:D10','le',"'Input limits'!B3:B4");
    await add(2,'B4:C4','ge','B5:C5');
    await add(3,'B4','integer');
  }

  await resize(1740,1000);
  await openOffice(filename,grid);
  await visible('B4','1.00');
  await visible('C4','2.00');
  await open();
  await add(1,'B4','le','-1');
  await preview('infeasible');
  assert.equal(await evaluate(`${ui(apply)}.disabled`),true);
  await regularModel();
  await preview('optimal');
  await matches(planCell('B4','td:last-child'),'4','Solver displays the chosen East batch value');
  await matches(planCell('C4','td:last-child'),'6','Solver displays the chosen West batch value');
  assert.match(await evaluate(`${ui(selection)}.textContent`),/D8.*10.*→.*34/u);
  assert.equal(await evaluate(`${ui(apply)}.disabled`),true);
  await visible('B4','1.00');
  await visible('C4','2.00');
  await clickReady(selected,'choose the verified result');
  await clickReady(dialog+' summary','show evaluated constraints');
  await shot('xlsx-123-solver-constraints-preview');
  passed('XLSX-E178');
  await set(field('目标'),'min');
  assert.equal(await evaluate(`${ui(apply)}.disabled && !${ui(selection)}`),true);
  await set(field('目标'),'max');
  await preview('optimal');
  await clickReady(selected,'select the verified optimal values to apply');
  await clickReady(apply+':not(:disabled)','apply the selected Solver result');
  await until(()=>evaluate(`!${ui(dialog)}`),'applied Solver closes');
  await visible('B4','4.00');
  await visible('C4','6.00');
  await visible('D8','34.00');
  await saveDocument();
  const path=join(project,filename);
  const file=unzipSync(readFileSync(path));
  const xml=Buffer.from(file['xl/worksheets/sheet1.xml']).toString();
  assert.match(xml,/<(?:\w+:)?c\b[^>]*r="B4"[^>]*><(?:\w+:)?v>4</u);
  assert.match(xml,/<(?:\w+:)?c\b[^>]*r="C4"[^>]*><(?:\w+:)?v>6</u);
  assert.match(xml,/<(?:\w+:)?f>SUMPRODUCT\(B4:C4,B7:C7\)<\/(?:\w+:)?f><(?:\w+:)?v>34</u);
  await reopenSavedOffice(filename,grid);
  await visible('B4','4.00');
  await visible('C4','6.00');
  await visible('D8','34.00');
  await shot('xlsx-123-solver-native-values-reopened');
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx123-solver-saved-reopened.xlsx'));

  await open();
  await regularModel();
  await set(field('目标'),'min');
  await preview('optimal');
  await clickReady(selected,'select a proposal to exercise workbook revision checks');
  const id=await activeDocument();
  const current=await host.runtime.dispatch('document.status',{id});
  await host.runtime.dispatch('document.command',{id,revision:current.revision,
    command:{kind:'sheet.setTypedCell',sheetId:'workbook:sheet:1',cell:'C7',content:{kind:'number',value:9}}});
  await clickReady(apply+':not(:disabled)','reject a now-stale Solver proposal');
  await until(()=>evaluate(`(() => {
    const pane=${ui(dialog)};
    return pane && !pane.querySelector('.sheet-solver-choice') && /版本|重新求解/u.test(pane.querySelector('.sheet-solver-message').textContent);
  })()`),'stale Solver candidate has no writable selection');
  const revised=await host.runtime.dispatch('document.status',{id});
  assert.equal(revised.revision,current.revision+1);
  await shot('xlsx-123-solver-stale-proposal-rejected');
  await clickReady(button('关闭'),'close Solver');
  await host.runtime.dispatch('document.command',{id,revision:revised.revision,direction:'undo'});
  passed('XLSX-E179');
}
