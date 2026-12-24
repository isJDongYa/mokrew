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

const filename='xlsx-113-compound-revisions.xlsx';
export const xlsxCompoundRevisionFixtures=[filename];
const grid='.worksheet-grid:not([hidden])';
const cells=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
const nameBox='.worksheet-formula-editing > input:first-child';
const replace='.sheet-find-dialog[open]';
const action=title=>replace+' button[aria-label='+JSON.stringify(title)+']';
const field=title=>replace+' :is(input,select)[aria-label='+JSON.stringify(title)+']';
const revisions='.sheet-revision-history';
const row=revisions+' .sheet-revision-record';
const status='.sheet-peer-status:not([hidden])';
const latest='Review complete';

export async function checkXlsxCompoundRevisions({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,hit,resize,
  project,savedChecklistSamples,host,call,pressEnter,mouseClick,ui,passed}) {
  const wait=(selector,caption)=>until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const visible=(ref,value)=>until(()=>evaluate(ui(cells(ref))+'?.textContent.trim() === '+JSON.stringify(value)),ref+' renders '+value);
  async function enter(ref) {
    await until(()=>evaluate(`new Promise(resolve=>{
      const entry=${ui(nameBox)};
      requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(entry?.isConnected&&entry===${ui(nameBox)}&&entry.getBoundingClientRect().width>0)));
    })`),'name box is mounted and stable');
    await pressEnter(nameBox,ref);
    await wait(cells(ref.split(':')[0])+'.worksheet-active-cell','select native cells '+ref);
  }
  async function setField(title,value) {
    await wait(field(title),title+' editing field is visible');
    await evaluate(`(() => { const input=${ui(field(title))}; input.value=${JSON.stringify(value)}; input.dispatchEvent(new Event('input',{bubbles:true})); })()`);
  }
  async function clickReady(selector,caption) {
    await until(()=>evaluate(`new Promise(resolve=>{
      const entry=${ui(selector)};
      requestAnimationFrame(()=>requestAnimationFrame(()=>{
        if (!entry?.isConnected || entry!==${ui(selector)}) { resolve(false); return; }
        const bounds=entry.getBoundingClientRect();
        const at=document.elementFromPoint(bounds.left+bounds.width/2,bounds.top+bounds.height/2);
        resolve(!!at && entry.contains(at));
      }));
    })`),caption+' receives pointer input');
    await mouseClick(selector);
  }

  await resize(1740,1000);
  await openOffice(filename,grid);
  await visible('F4','Review pending');
  await hit('enter the native worksheet editor','.document-mode[aria-label="编辑"]');
  await enter('F4:F5');
  await call('Input.dispatchKeyEvent',{type:'rawKeyDown',key:'h',code:'KeyH',modifiers:2,windowsVirtualKeyCode:72});
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:'h',code:'KeyH',modifiers:2});
  await wait(replace,'workbook replacement dialogue opens');
  await setField('范围','selection');
  await setField('查找内容','Review pending');
  await setField('替换为',latest);
  await clickReady(action('预览替换'),'preview the compound replacement');
  await until(()=>evaluate(ui(replace+' .sheet-find-status')+'?.dataset.sheetReplaceableCount === "2"'),'both selected cells can be replaced');
  await clickReady(action('全部替换'),'commit one compound replacement');
  await visible('F4',latest);
  await visible('F5',latest);
  await clickReady(action('关闭'),'close worksheet replacement');
  await saveDocument();
  const path=join(project,filename);
  const saved=unzipSync(readFileSync(path));
  const logPaths=Object.keys(saved).filter(name=>name.includes('/echo-revision-'));
  assert.equal(logPaths.length,1);
  const logs=Buffer.from(saved[logPaths[0]]).toString();
  assert.match(logs,/<rcc rId="13" sId="42">[\s\S]*?<rcc rId="14" sId="42">/u);
  assert.equal(logs.match(/Review complete/g)?.length,2);
  await reopenSavedOffice(filename,grid);
  await visible('F4',latest);
  await visible('F5',latest);
  await clickReady('.document-reading-controls button[aria-label="工作簿修订历史"]','inspect native workbook revision history');
  const fresh=await until(()=>evaluate(`(() => {const entries=Array.from(document.querySelectorAll(${JSON.stringify(row)}))
    .filter(entry=>entry.textContent.includes('Review complete'));return entries.length===2 ? entries.map(entry=>({batch:entry.dataset.revisionBatch,text:entry.textContent})) : false;})()`),
    'two appended records render from the one saved batch');
  assert.equal(new Set(fresh.map(entry=>entry.batch)).size,1);
  for(const entry of fresh) assert.match(entry.text,/mokrew.*Review pending.*Review complete/u);
  await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(row)})).find(entry=>entry.textContent.includes('Review complete')).scrollIntoView({block:'start'})`);
  await until(()=>evaluate(`(() => {
    const panel=${ui(revisions)};
    const list=panel.querySelector('.sheet-revision-rows').getBoundingClientRect();
    const records=Array.from(panel.querySelectorAll('.sheet-revision-record')).filter(entry=>entry.textContent.includes('Review complete'));
    return records.length===2 && records.every(record=>{
      const rect=record.getBoundingClientRect();
      return rect.top>=list.top-1 && rect.bottom<=list.bottom;
    }) && panel.getAnimations().every(animation=>animation.playState==='finished');
  })()`),
    'workbook revision history paints its appended shared identity');
  await shot('xlsx-113-native-compound-revision-identity-reopened');
  await clickReady(revisions+' button[aria-label="关闭"]','close shared revision history');
  if(savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx113-native-revision-batch-reopened.xlsx'));
  passed('XLSX-E287');

  const id=await activeDocument();
  const observed=await host.runtime.dispatch('document.status',{id});
  const workspace=observed.workspaceId;
  const another=await host.runtime.dispatch('session.new',{name:'Native worksheet review in the second session',workspace});
  const other=await host.runtime.dispatch('document.open',{path,session:another.id,workspace});
  assert.notEqual(other.id,id);
  const scope={id:other.id,session:another.id,workspace};
  await host.runtime.dispatch('document.mode',{...scope,edit:true});
  await host.runtime.dispatch('document.command',{...scope,command:{kind:'sheet.setTypedCell',sheetId:'workbook:sheet:42',cell:'F4',
    content:{kind:'inlineString',value:{kind:'plain',text:'Peer approved'}}}});
  await wait(status+'[data-peer-state=draft]','the visible workbook reports the other session’s pending draft');
  await shot('xlsx-113-other-session-worksheet-draft');
  await host.runtime.dispatch('document.save',scope);
  await wait(status+'[data-peer-state=saved]','the visible workbook reports the other session’s newer saved version');
  assert.deepEqual((await host.runtime.dispatch('document.status',{id})).peerChanges,{drafts:0,saved:true});
  await shot('xlsx-113-other-session-saved-status');
  await clickReady(status+'[data-peer-state=saved]','open the file version details from the worksheet status');
  await wait('.xlsx-file-versions[open]','saved source conflict opens the native workbook version dialogue');
  await shot('xlsx-113-other-session-saved-worksheet-conflict');
  await clickReady('.xlsx-file-versions button[aria-label="关闭"]','close workbook version details');
  await reopenSavedOffice(filename,grid);
  await visible('F4','Peer approved');
  await visible('F5',latest);
  assert.equal(await evaluate('Boolean('+ui(status)+')'),false);
  if(savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx113-peer-saved-native-reopened.xlsx'));
  passed('XLSX-E288');
}
