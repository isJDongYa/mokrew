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
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';

const fixture='xlsx-04-tables-validation-review.xlsx';
export const nameBoxFixtures=[fixture];
const grid='.worksheet-grid:not([hidden])';
const nameBox='.worksheet-formula > input:first-child';
const picker='.worksheet-name-list:not([hidden])';
const message='.worksheet-name-error[role=alertdialog]';

function readSelection(evaluate,ui) {
  return evaluate(`(()=>{
    const t=${ui(grid)};
    return {name:${ui(nameBox)}?.value,input:${ui('.worksheet-formula-input')}?.value,
      active:t.querySelector('td.worksheet-active-cell')?.dataset.cell,
      selected:[...new Set([...t.querySelectorAll('td[aria-selected=true]')].map(td=>td.dataset.cell))]};
  })()`);
}

export async function checkVisibleSelection({evaluate,ui,until},first,expected,name=first,label='select '+expected.join(',')) {
  const snapshot=()=>readSelection(evaluate,ui);
  await until(async()=>{const s=await snapshot();return s.name===name&&s.active===first&&s.selected.length===expected.length},label);
  const state=await snapshot();
  assert.deepEqual(state.selected.slice().sort(),expected.slice().sort());
  return state;
}

export async function checkNameBoxRange({resize,host,activeDocument,openOffice,until,evaluate,ui,click,mouseClick,pressEnter,shot,
  saveDocument,project,savedChecklistSamples,reopenSavedOffice,call}) {
  const trace=[];
  const wait=selector=>until(()=>evaluate('Boolean('+ui(selector)+'?.getClientRects().length)'),selector);
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const frames=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const enter=async ref=>{await pressEnter(nameBox,ref);await frames()};
  const check=async(label,name,first,end,input)=>{
    const expected=[];
    for(let r=Number(first.slice(1));r<=Number(end.slice(1));r++){
      for(let c=first.charCodeAt(0);c<=end.charCodeAt(0);c++)expected.push(String.fromCharCode(c)+r);
    }
    const state=await checkVisibleSelection({evaluate,ui,until},first,expected,name,label);
    assert.equal(state.input,input);
    const {revision,dirty}=await status();
    trace.push({label,...state,revision,dirty});
    await shot('namebox-'+label);
  };
  async function esc(){
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
    await frames();
  }
  async function list(label,expected,choice){
    await mouseClick(picker);
    const item=name=>'[role=menuitem][aria-label="'+name+'"]';
    await wait(item(expected[0]));
    const choices=await evaluate(`[...document.querySelectorAll('[role=menuitem]')].filter(e=>e.getClientRects().length).map(e=>e.getAttribute('aria-label'))`);
    assert.deepEqual(choices,expected);
    trace.push({label,choices});
    await shot('namebox-'+label);
    if(choice)await mouseClick(item(choice));else await esc();
    await frames();
  }
  await resize(1728,1000);
  await openOffice(fixture,grid);
  if(!await evaluate('Boolean('+ui('.worksheet-formula-editing > input:first-child')+')'))await click('.document-mode[aria-label="编辑"]');
  await wait('.worksheet-formula-editing > input:first-child');
  const revision=(await status()).revision;
  await enter('C4:C7');
  await check('column','C4','C4','C7','17');
  await enter('H4:J6');
  await check('box','H4','H4','J6','');
  await evaluate(`(()=>{const b=${ui(nameBox)};b.focus();b.value="B6:D10";})()`);
  await esc();
  await check('cancel','H4','H4','J6','');
  await list('names',['ReviewRecords'],'ReviewRecords');
  await check('table','ReviewRecords','A4','F21','RV-1');
  await enter('A0:B2');
  await wait(message);
  await shot('namebox-warning');
  await mouseClick(message+' .primary-button');
  await check('dismiss','ReviewRecords','A4','F21','RV-1');
  await enter('h4');
  await check('lowercase','H4','H4','H4','');
  await enter('ReviewRecords');
  await check('typed-table','ReviewRecords','A4','F21','RV-1');
  await enter('H4:J6');
  assert.equal((await status()).revision,revision);
  await enter('HarborRange');
  await until(async()=> (await status()).revision>revision,'name creation on the current rectangle');
  await check('define','HarborRange','H4','J6','');
  const defined=await status();
  assert.equal(defined.dirty,true);
  await enter('C4:C7');
  await enter('harborrange');
  await check('typed-name','HarborRange','H4','J6','');
  await enter('C4:C7');
  await list('both',['HarborRange','ReviewRecords'],'HarborRange');
  await check('pick','HarborRange','H4','J6','');
  assert.equal((await status()).revision,defined.revision);
  await saveDocument();
  const file=join(project,fixture);
  const workbook=strFromU8(unzipSync(readFileSync(file))['xl/workbook.xml']);
  assert.match(workbook,/<(?:\w+:)?definedName\b[^>]*name="HarborRange"[^>]*>(?:'|&apos;)?Review(?:'|&apos;)?!\$H\$4:\$J\$6<\/(?:\w+:)?definedName>/u);
  if(savedChecklistSamples)copyFileSync(file,join(savedChecklistSamples,'name.xlsx'));
  await reopenSavedOffice(fixture,grid);
  await wait(picker);
  await list('reopen',['HarborRange','ReviewRecords'],'HarborRange');
  await check('restored','HarborRange','H4','J6','');
  assert.equal((await status()).dirty,false);
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'trace.json'),JSON.stringify(trace,null,2)+'\n');
  console.log('Checked name box navigation, cancellation, invalid ranges and persisted workbook names');
}
