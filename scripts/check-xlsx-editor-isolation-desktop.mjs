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
import { copyFileSync,mkdirSync,readFileSync } from 'node:fs';
import { dirname,join } from 'node:path';
import { pathToFileURL } from 'node:url';

const simple='xlsx-79-native-formula-workbench.xlsx';
const charted='xlsx-80-viewport-chart-rendering.xlsx';
const filename='Handover workbook.xlsx';
const grid='.worksheet-grid:not([hidden])';
const sheetCell=(ref)=>grid+' td[data-cell='+JSON.stringify(ref)+']';
const chart=grid+' .worksheet-drawing[data-chart-preview]';
const box='.worksheet-formula > input:first-child';
const edit='.document-mode[aria-label="编辑"]';
const zoom='.sheet-status-tools input[data-zoom]';
const input='.worksheet-editing .worksheet-cell-input';
const formulaField='.worksheet-formula-input';
const openRow=(path)=>'.file-row[data-path='+JSON.stringify(path)+']';
const tabFor=(path)=>'.tab button.title[title='+JSON.stringify(path)+']';
export const xlsxEditorIsolationFixtures=[simple,charted];

export async function checkXlsxEditorIsolation({activeDocument,evaluate,until,hit,pressEnter,valueOf,saveDocument,
  gridValue,tree,project,host,ui,resize,shot,call,savedChecklistSamples,passed}) {
  const runtime=join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(runtime).href);
  const paths=[join(project,'A Keyboard source',filename),join(project,'B Chart source',filename)];
  for (const [index,source] of xlsxEditorIsolationFixtures.entries()) {
    mkdirSync(dirname(paths[index]),{recursive:true});
    copyFileSync(join(project,source),paths[index]);
  }
  const originals=paths.map(path=>readFileSync(path));
  const status=(id)=>host.runtime.dispatch('document.status',{id});
  const keys={Tab:9,Enter:13,F2:113,s:83,a:65};
  const key=async (value,modifiers=0)=>{
    const code=value.length===1?'Key'+value.toUpperCase():value;
    const windowsVirtualKeyCode=keys[value];
    await call('Input.dispatchKeyEvent',{type:'keyDown',key:value,code,windowsVirtualKeyCode,modifiers,
      ...(value==='Enter' ? {text:'\r',unmodifiedText:'\r'} : {})});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key:value,code,windowsVirtualKeyCode,modifiers});
  };
  const wait=(selector,description)=>until(()=>evaluate('Boolean('+ui(selector)+')'),description);
  const focus=(selector)=>evaluate(ui(selector)+'.focus({preventScroll:true})');
  const selected=(path)=>until(()=>evaluate(ui(tabFor(path))+'?.getAttribute("aria-current")==="true" && Boolean('+ui(grid)+')'),'open '+path);
  const modifier=process.platform==='darwin'?4:2;
  async function tabTo(selector) {
    for (let step=0;step<120;step++) {
      if(await evaluate('document.activeElement?.matches('+JSON.stringify(selector)+')')) return;
      await key('Tab');
    }
    throw new Error('Keyboard focus could not reach '+selector);
  }
  async function location(ref) {
    await pressEnter(box,ref);
    await wait(sheetCell(ref)+'.worksheet-active-cell','selected native cell '+ref);
  }
  async function activate(path) {
    await hit('activate same-name file '+path,tabFor(path));
    await selected(path);
  }

  await resize(1720,980);
  const fileList='.file-list[aria-label]';
  if (!await evaluate('Boolean('+ui(fileList)+')')) await hit('restore the Files dock','#activity [data-rail-view=files]');
  await wait(fileList,'Explorer keyboard entry point');
  const workspace=host.runtime.snapshot().workspaces.find(item=>item.path===project);
  assert.ok(workspace);
  await valueOf('select[aria-label="文件工作区"]',workspace.id);
  await wait(openRow(dirname(paths[0])),'first workbook folder is visible');
  await focus(fileList);
  await tabTo(openRow(dirname(paths[0])));
  await key('Enter');
  await wait(openRow(paths[0]),'keyboard opens the folder to its workbook');
  await tabTo(openRow(paths[0]));
  await key('Enter');
  await selected(paths[0]);
  const first=await activeDocument();
  const firstName=(await host.runtime.dispatch('document.preview',{id:first,view:'workbench'})).content.workbook.sheets[0].name;
  await tabTo(edit);
  await key('Enter');
  await wait('.worksheet-formula-editing','keyboard enters real edit mode');
  await tabTo(box);
  await key('a',modifier);
  await call('Input.insertText',{text:'F8'});
  await key('Enter');
  await wait(sheetCell('F8')+'.worksheet-active-cell','keyboard name box selects F8');
  await tabTo(grid+' .worksheet-cell-input');
  await key('F2');
  await wait(input,'keyboard opens the in-cell editor');
  await key('a',modifier);
  await call('Input.insertText',{text:'Keyboard round trip'});
  await key('Enter');
  await gridValue(firstName,'F8','Keyboard round trip');
  await key('s',modifier);
  await until(async()=>!(await status(first)).dirty && !readFileSync(paths[0]).equals(originals[0]),
    'keyboard activation of Save writes the native workbook to disk');
  const keyboardSaved=open(paths[0],readFileSync(paths[0]));
  const firstSheet=keyboardSaved.ast().workbook.sheets[0].id;
  const value=(book,id,ref)=>book.ast().worksheets.get(id).cells.find(item=>item.reference===ref)?.content?.value?.text;
  assert.equal(value(keyboardSaved,firstSheet,'F8'),'Keyboard round trip');
  keyboardSaved.close();
  await shot('xlsx-keyboard-native-save');
  passed('XLSX-V404');

  await location('E6');
  await until(()=>evaluate(`new Promise(resolve=>{
    const start=${ui(formulaField + ':not([readonly])')};
    requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(Boolean(start?.isConnected
      && start===${ui(formulaField + ':not([readonly])')}))));
  })`),'the formula bar has accepted the saved workbook revision');
  await pressEnter(formulaField,'First file draft only');
  await gridValue(firstName,'E6','First file draft only');
  await valueOf(zoom,'125%');
  await until(()=>evaluate('getComputedStyle('+ui(grid)+').zoom==="1.25"'),'first workbook has its own zoom');
  await hit('expand the chart workbook folder',openRow(dirname(paths[1])));
  await hit('open the second workbook with the same file name',openRow(paths[1]));
  await selected(paths[1]);
  const second=await activeDocument();
  assert.notEqual(first,second);
  await hit('select native Outline report','.worksheet-tab[aria-label="Outline report"]');
  if (!await evaluate('Boolean('+ui('.worksheet-formula-editing')+')')) await hit('edit the second workbook',edit);
  await wait('.worksheet-formula-editing','second workbook editable');
  await gridValue('Outline report','A1');
  assert.equal(await evaluate('getComputedStyle('+ui(grid)+').zoom'),'1');
  await location('D188');
  await pressEnter(formulaField,'Second file draft only');
  await gridValue('Outline report','D188','Second file draft only');
  await valueOf(zoom,'85%');
  await until(()=>evaluate('getComputedStyle('+ui(grid)+').zoom==="0.85"'),'second workbook stores distinct zoom');
  assert.equal((await status(first)).dirty,true);
  assert.equal((await status(second)).dirty,true);

  await activate(paths[0]);
  assert.equal(await activeDocument(),first);
  await wait(sheetCell('E7')+'.worksheet-active-cell','first workbook restores the selection after its Enter commit');
  await gridValue(firstName,'E6','First file draft only');
  assert.equal(await evaluate('getComputedStyle('+ui(grid)+').zoom'),'1.25');
  await activate(paths[1]);
  assert.equal(await activeDocument(),second);
  await wait(sheetCell('D189')+'.worksheet-active-cell','second workbook restores the selection after its Enter commit');
  await gridValue('Outline report','D188','Second file draft only');
  assert.equal(await evaluate('getComputedStyle('+ui(grid)+').zoom'),'0.85');
  await shot('xlsx-same-name-file-second-draft');

  await location('A2');
  await evaluate(`(() => {
    const idle=window.requestIdleCallback.bind(window),cancel=window.cancelIdleCallback.bind(window);
    const result=window.sameNameIdle={jobs:new Map(),stale:[],cancelled:0};
    let counter=0;
    window.requestIdleCallback=(run,options)=>{
      if (run.name!=='paintChart') return idle(run,options);
      const id=--counter;
      result.jobs.set(id,run);
      result.stale.push(run);
      return id;
    };
    window.cancelIdleCallback=id=>{ if (result.jobs.delete(id)) result.cancelled++; else cancel(id); };
    result.restore=()=>{window.requestIdleCallback=idle;window.cancelIdleCallback=cancel};
  })()`);
  try {
    await location('F150');
    await until(()=>evaluate('window.sameNameIdle.jobs.size>0 && Boolean('+ui(chart+'[data-chart-preview="queued"]')+')'),
      'one workbook has an outstanding chart render task');
    await activate(paths[0]);
    await until(()=>evaluate('window.sameNameIdle.jobs.size===0 && window.sameNameIdle.cancelled>0'),
      'switching workbook cancels its real chart render task');
    await evaluate(`(() => {
      for (const task of window.sameNameIdle.stale) task({didTimeout:true,timeRemaining:()=>0});
    })()`);
    assert.equal(await activeDocument(),first);
    assert.equal(await evaluate('Boolean('+ui(chart+' canvas')+')'),false);
    await gridValue(firstName,'E6','First file draft only');
  } finally { await evaluate('window.sameNameIdle.restore()') }
  await shot('xlsx-same-name-file-stale-render-rejected');
  await saveDocument();
  await until(async()=>!(await status(first)).dirty,'save the first isolated draft');
  const firstBytes=readFileSync(paths[0]);
  const savedFirst=open(paths[0],firstBytes);
  assert.equal(value(savedFirst,firstSheet,'F8'),'Keyboard round trip');
  assert.equal(value(savedFirst,firstSheet,'E6'),'First file draft only');
  savedFirst.close();
  assert.deepEqual(readFileSync(paths[1]),originals[1]);
  await activate(paths[1]);
  await location('D188');
  await gridValue('Outline report','D188','Second file draft only');
  await saveDocument();
  await until(async()=>!(await status(second)).dirty,'save the second isolated draft');
  const secondBytes=readFileSync(paths[1]);
  const savedSecond=open(paths[1],secondBytes);
  const outline=savedSecond.ast().workbook.sheets.find(sheet=>sheet.name==='Outline report');
  assert.equal(value(savedSecond,outline.id,'D188'),'Second file draft only');
  savedSecond.close();
  assert.deepEqual(readFileSync(paths[0]),firstBytes);
  if(savedChecklistSamples) for (const [index,path] of paths.entries()) {
    copyFileSync(path,join(savedChecklistSamples,'xlsx-isolated-'+(index+1)+'-reopened.xlsx'));
  }
  passed('XLSX-V405','XLSX-V406');
}
