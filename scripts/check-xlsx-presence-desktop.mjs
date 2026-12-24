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
import { copyFileSync,readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const filename='xlsx-66-native-ledger-writeback.xlsx';
export const xlsxPresenceFixtures=[filename];
const sheet='workbook:sheet:1';
const grid='.worksheet-grid:not([hidden])';
const name='.worksheet-formula-editing > input:first-child';
const cell=ref=>grid+' td[data-cell="'+ref+'"]';
const remote='.worksheet-peer-selection';
const label='.worksheet-peer-name'+'[data-peer-name="林舟"]';

export async function checkXlsxPresence({openOffice,activeDocument,host,ui,evaluate,until,hit,shot,resize,mouseClick,
  call,pressEnter,gridValue,saveDocument,reopenSavedOffice,savedChecklistSamples,project}) {
  const path=join(project,filename);
  const original=readFileSync(path);
  const wait=(selector,message)=>until(()=>evaluate('Boolean('+ui(selector)+')'),message);
  const active=ref=>wait(cell(ref)+'.worksheet-active-cell',ref+' remains the active cell');
  const key=async (key,windowsVirtualKeyCode)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
  };
  await resize(1610,940);
  await openOffice(filename,grid);
  await hit('edit ledger','button.document-mode[aria-label="编辑"]');
  await wait(name,'name box ready');
  await pressEnter(name,'C3');
  await active('C3');
  const id=await activeDocument();
  const runtime=(operation,fields={})=>host.runtime.dispatch('document.'+operation,{id,...fields});
  const baseline=await runtime('status');
  const workspace=baseline.workspaceId;
  const session=(await host.runtime.dispatch('session.new',{workspace,name:'XLSX selection review'})).id;
  const second=await host.runtime.dispatch('document.open',{path,editor:true,session,workspace});
  assert.equal(second.id,id);
  const scope={session,workspace};
  const client='native-review-103';
  const peer=(fields={})=>runtime('sheetPresence',{...scope,client,name:'林舟',...fields});
  const change=async fields=>runtime('command',{...scope,revision:(await runtime('status')).revision,...fields});
  const selection={sheet,origin:{row:3,column:3},extent:{row:5,column:5}};
  const publish=async (area=selection)=>peer({revision:(await runtime('status')).revision,selection:area});
  await until(async()=> (await publish()).peers.some(p=>p.sheet===sheet&&p.start.row===3&&p.start.column===3),'the peer receives the desktop selection');
  await wait(label,'visible peer name');
  await wait(cell('C3')+' '+remote,'first corner of peer selection');
  await wait(cell('E5')+' '+remote,'peer outline extends to the last cell');
  assert.equal(await evaluate('document.querySelectorAll('+JSON.stringify(label)+').length'),1);
  assert.equal(await evaluate('getComputedStyle('+ui(label)+').pointerEvents'),'none');
  assert.equal(await evaluate(ui(label)+'.textContent'),'林舟');
  assert.equal(await evaluate('getComputedStyle('+ui(cell('C3')+' '+remote)+').borderStyle.includes("dashed")'),true);
  const tagHit=await evaluate('(()=>{const t='+ui(label)+',r=t.getBoundingClientRect(),c='+ui(cell('C3'))+'.getBoundingClientRect(); return [r.width>20 && r.height>=16,Math.abs(r.bottom-c.top)<2,document.elementFromPoint(r.x+r.width/2,r.y+r.height/2)?.closest("td")?.dataset.cell]})()');
  assert.deepEqual(tagHit,[true,true,'C2']);
  const handle=grid+' .worksheet-fill-handle:not([hidden])';
  await wait(handle,'local fill handle remains accessible');
  assert.equal(await evaluate('(()=>{const h='+ui(handle)+',r=h.getBoundingClientRect(); return h.contains(document.elementFromPoint(r.x+r.width/2,r.y+r.height/2))})()'),true);
  await shot('xlsx-103-remote-and-local');
  await mouseClick(cell('E5'));
  await active('E5');
  await publish({...selection,sheet:'workbook:sheet:2'});
  await until(()=>evaluate('!'+ui(label)),'peer switches to another sheet');
  await pressEnter(name,'C3');
  await active('C3');
  await publish();
  await wait(label,'peer returns');
  assert.equal((await runtime('status')).revision,baseline.revision);
  assert.deepEqual(readFileSync(path),original);
  console.log('XLSX-103: two sessions share one workbook, scoped selection and non-intercepting name, outline, cell and fill handle verified.');
  await change({command:{kind:'sheet.insertRows',sheetId:sheet,beforeRow:3,count:1}});
  await active('C4');
  await gridValue('Field report','C4','127');
  await change({direction:'undo'});
  await active('C3');
  await change({direction:'redo'});
  await active('C4');
  await shot('xlsx-103-remapped-after-redo');
  const editor=grid+'.worksheet-editing .worksheet-cell-input';
  await mouseClick(cell('C4'));
  await key('F2',113);
  await wait(editor,'cell draft active');
  await call('Input.insertText',{text:'obsolete'});
  const latest=await change({command:{kind:'sheet.setCell',sheet,cell:'C4',value:815}});
  await wait('.sheet-peer-status[data-peer-state=conflict]','new remote value warns without replacing the draft');
  await shot('xlsx-103-draft-conflict');
  await key('Enter',13);
  await until(()=>evaluate(ui(editor)+'?.value.includes("obsolete")'),'stale draft remains available for copying');
  assert.equal((await runtime('status')).revision,latest.revision);
  await key('Escape',27);
  await gridValue('Field report','C4','815');
  await active('C4');
  await publish();
  await wait(label,'current remote range');
  await peer({leave:true});
  await until(()=>evaluate('!'+ui(label)),'peer leaves and overlay disappears');
  await saveDocument();
  await reopenSavedOffice(filename,grid);
  await gridValue('Field report','C4','815');
  await gridValue('Field report','A4','Shared calibration label');
  const xml=Buffer.from(unzipSync(readFileSync(path))['xl/worksheets/sheet1.xml']).toString();
  assert.match(xml,/SUM\(C4\*2\)/u);
  assert.doesNotMatch(xml,/obsolete|林舟/u);
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-103-shared-ledger.xlsx'));
  console.log('XLSX-103: remote insert, undo and redo remap C3 / C4. Stale draft blocked. Saved 815, adjacent label and formula verified on reopen.');
}
