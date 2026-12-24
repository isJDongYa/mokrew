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
import {sha} from './xlsx-function-roundtrip.mjs';

// Use independent copies of actual External saves. The scenario never edits the originals.
const id=process.env.MOKREW_XLSX_DATE_CASE??'da3i';
const name=id+'.xlsx';
export const dateExchangeFixtures=[{name,create:target=>{
  assert.match(id,/^(da3|db2)[if]$/);
  assert.ok(process.env.MOKREW_XLSX_DATE_EXCHANGE,'Point MOKREW_XLSX_DATE_EXCHANGE to the date-system exchange files');
  copyFileSync(join(process.env.MOKREW_XLSX_DATE_EXCHANGE,name),target);
}}];
export async function checkDateExchange({activeDocument,host,call,ui,evaluate,until,resize,openOffice,mouseClick,
    shot,project,savedChecklistSamples}){
  const grid='.worksheet-grid:not([hidden])';
  const cell=grid+' td[data-cell="B4"]';
  const text=()=>evaluate(ui(cell)+'?.textContent.trim()');
  const visible=s=>evaluate('Boolean('+ui(s)+'?.getClientRects().length)');
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const original=()=>sha(readFileSync(join(project,name)));
  const log={id,sha256:original(),states:[]};
  await resize(1728,1000);
  await openOffice(name,grid);
  const editor='.worksheet-formula-editing';
  if(!await visible(editor))await mouseClick('.document-mode[aria-label="编辑"]');
  await until(()=>visible(editor),'mount editor');
  const expected=id.startsWith('da')?'2025.09.02':'2025.09.03';
  const view=async (action,want,delta)=>{
    await until(async()=>await text()===want,'Values!B4 displays '+want);
    const state=await status();
    if(delta!==undefined)assert.equal(state.cursor,log.states[0].cursor+delta);
    const tabs=await evaluate('[...document.querySelectorAll(".worksheet-tab")].filter(t=>t.getClientRects().length).map(t=>t.ariaLabel)');
    assert.ok(tabs.includes('Values'));
    assert.ok(!tabs.includes('Archived Inputs'));
    log.states.push({action,value:await text(),cursor:state.cursor,tabs});
    await shot('calendar-'+id+'-'+action);
  };
  await view('open',expected);
  await mouseClick(cell);
  await call('Input.insertText',{text:'44442'});
  const key={key:'Enter',code:'Enter',windowsVirtualKeyCode:13};
  await call('Input.dispatchKeyEvent',{type:'keyDown',...key,text:'\r'});
  await call('Input.dispatchKeyEvent',{type:'keyUp',...key});
  await view('trial','2025.09.04',1);
  await mouseClick('.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await view('undo',expected,0);
  assert.equal(original(),log.sha256);
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'date-'+id+'.json'),JSON.stringify(log,null,2)+'\n');
}
