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
import {createHash} from 'node:crypto';
import {extname,join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {setTimeout as delay} from 'node:timers/promises';

export const homeFixtures=['xlsx-04-tables-validation-review.xlsx'];
export async function homeTools(ctx,record,source=homeFixtures[0]) {
  const {openOffice,activeDocument,host,resize,hit,evaluate,call,mouseClick,mousePoint,ui,until,pressEnter,project,
    savedChecklistSamples,saveDocument,reopenSavedOffice,shot,tree}=ctx;
  const grid='.worksheet-grid:not([hidden])', field='.worksheet-formula-editing > input:first-child';
  const bar='.worksheet-formula-editing > .worksheet-formula-input';
  const button=caption=>'button[aria-label='+JSON.stringify(caption)+']';
  const tool=caption=>'.sheet-ribbon '+button(caption);
  const menu=caption=>'[role=menu] '+button(caption);
  const path=join(project,source);
  const sha=()=>createHash('sha256').update(readFileSync(path)).digest('hex');
  const report={source,original:sha(),cases:{}};
  const shown=sel=>evaluate('Boolean('+ui(sel)+'?.getClientRects().length)');
  const wait=sel=>until(()=>shown(sel),sel);
  const gone=sel=>until(async()=>!await shown(sel),'close '+sel);
  const value=sel=>evaluate(ui(sel)+'.value');
  const text=sel=>evaluate(ui(sel)+'.textContent.trim()');
  const frame=()=>delay(75);
  const click=async sel=>{
    await wait(sel);
    await frame();
    await evaluate(ui(sel)+'.scrollIntoView({block:"nearest",inline:"nearest"})');
    await until(()=>evaluate('(()=>{const n='+ui(sel)+';if(!n||n.disabled)return false;const b=n.getBoundingClientRect();return n.contains(document.elementFromPoint(b.x+b.width/2,b.y+b.height/2))})()'),'reachable '+sel);
    await mouseClick(sel);
    await frame();
  };
  const hover=async sel=>{
    await evaluate(ui(sel)+'.scrollIntoView({block:"nearest",inline:"nearest"})');
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...await mousePoint(sel)});
    await frame();
  };
  const key=async(key,code,number)=>{
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key,code,windowsVirtualKeyCode:number,
      ...(key==='Enter'&&type==='keyDown'?{text:'\r',unmodifiedText:'\r'}:{})});
    await frame();
  };
  const esc=()=>key('Escape','Escape',27), enter=()=>key('Enter','Enter',13);
  const type=async text=>{
    await evaluate('document.activeElement.select()');
    if(text) await call('Input.insertText',{text});
    else await key('Backspace','Backspace',8);
    await frame();
  };
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const preview=async(view,options={})=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view,...options})).content;
  const read=async(options={})=>Object.fromEntries((await preview('grid',{sheet:'workbook:sheet:1',rowStart:1,rowCount:10,
    columnStart:1,columnCount:12,...options})).rows.flatMap(row=>row.cells.map(cell=>[cell.ref,cell])));
  const history=label=>hit(label,'.office-quick-actions '+button(label)+':not(:disabled)');
  const painted=async()=>{
    const {revision}=await status();
    await until(()=>evaluate('Number('+ui(grid)+'?.dataset.documentRevision)==='+revision),'show worksheet revision '+revision);
    await delay(150);
  };
  const roundtrip=async(before,after,get)=>{
    await until(async()=>await get()===after,'applied '+after);
    await painted();
    await history('撤销');
    await until(async()=>await get()===before,'restored '+before);
    await painted();
    await history('重做');
    await until(async()=>await get()===after,'replayed '+after);
    await painted();
  };
  const select=async ref=>{
    await pressEnter(field,ref);
    await wait(grid+' td[data-cell="'+ref.split(':')[0]+'"].worksheet-active-cell');
    await delay(100);
  };
  const prove=async(id,details)=>{
    const {cursor,revision}=await status();
    report.cases[id]={...details,cursor,revision};
    console.log('Verified',id,JSON.stringify(report.cases[id]));
  };
  const finish=async(verify,surface=grid)=>{
    await saveDocument();
    await reopenSavedOffice(source,surface);
    const {createXlsxDocumentSession}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
    const ast=createXlsxDocumentSession(source,readFileSync(path)).ast();
    const native=[...ast.worksheets.values()][0];
    report.reopened=await verify(native,ast);
    report.saved=sha();
    assert.notEqual(report.saved,report.original);
    if(savedChecklistSamples){
      copyFileSync(path,join(savedChecklistSamples,record+extname(source)));
      writeFileSync(join(savedChecklistSamples,record+'.json'),JSON.stringify(report,null,2));
    }
  };
  await resize(1730,940);
  await openOffice(source,grid);
  if(!await shown(field))await hit('enable XLSX format editing','.document-mode[aria-label="编辑"]');
  await wait(field);
  await click('.document-ribbon [data-office-tab=home]');
  return {status,preview,read,select,esc,key,type,click,hover,enter,wait,gone,shown,value,text,tool,menu,button,grid,field,bar,
    prove,roundtrip,history,painted,finish,ui,until,evaluate,shot,frame,call};
}
