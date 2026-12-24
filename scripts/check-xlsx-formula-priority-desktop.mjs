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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {samples,withFormulas} from './xlsx-formula-priority-cases.mjs';

const fixture='xlsx-04-tables-validation-review.xlsx', shifts='xlsx-46-retention-grid-workbench.xlsx';
export const xlsxFormulaPriorityFixtures=[fixture,shifts];
const grid='.worksheet-grid:not([hidden])', names='.worksheet-formula-editing > input:first-child';
const bar='.worksheet-formula-editing > .worksheet-formula-input';
const dialog='.sheet-function-wizard[open]', result=dialog+' .sheet-function-result';
const arg=i=>dialog+' .sheet-function-row:nth-child('+i+') input';
const cell=ref=>grid+' td[data-cell="'+ref+'"]';
const ribbon='.document-ribbon ';
export async function checkXlsxFormulaPriority({activeDocument,host,evaluate,until,call,project,openOffice,ui,shot,hit,mouseClick,mousePoint,pressEnter,resize,passed,toggleMax,gridValue,tree}) {
  const read=selector=>evaluate(ui(selector)+'?.value');
  const wait=(selector,caption=selector)=>until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const frames=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))');
  const edit=async()=>{
    if (!await evaluate('Boolean('+ui(names)+')')) await hit('edit workbook','.document-mode[aria-label="编辑"]');
    await wait(names);
    await frames();
  };
  const key=async(key,windowsVirtualKeyCode,modifiers=0)=>{
    for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode,modifiers});
    await frames();
  };
  const status=async()=>(await host.runtime.dispatch('document.status',{id:await activeDocument()}));
  const changed=async work=>{
    const before=await status();
    await work();
    const after=await until(async()=>{const s=await status();return s.revision!==before.revision && s},'one committed change');
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision==='+JSON.stringify(String(after.revision))),'repaint latest revision');
    await frames();
    assert.equal(Math.abs(after.cursor-before.cursor),1);
  };
  const select=async ref=>{
    await wait(names);
    await pressEnter(names,ref);
    await wait(cell(ref)+'.worksheet-active-cell','active cell '+ref);
    await frames();
  };
  const checkAnnouncement=async(ref,state)=>{
    const message=await evaluate(ui(cell(ref)+' .sheet-calculation-issue')+'.title');
    assert.match(message,/NOLOCAL/u);
    assert.match(message,state);
    const label=await evaluate(ui(cell(ref))+'.getAttribute("aria-label")');
    assert.ok(label.includes(message),label);
    assert.doesNotMatch(label,/ · (空白|Blank)( · |$)/u);
    const speech=grid+' .worksheet-accessible-headings[role=status]';
    await until(()=>evaluate(ui(speech)+'.textContent.includes('+JSON.stringify(message)+')'),'announce '+ref+' calculation issue');
  };
  const fill=async(selector,value)=>{
    await evaluate('(() => {const node='+ui(selector)+';node.focus();node.value='+JSON.stringify(value)+';node.dispatchEvent(new Event("input",{bubbles:true}))})()');
  };
  const value=async expected=>{
    await until(()=>evaluate(ui(result)+'?.dataset.state==="ready" && '+ui(result)+'?.textContent.endsWith('+JSON.stringify('=  '+expected)+')'),'preview '+expected)
      .catch(async error=>{throw new Error(error.message+JSON.stringify(await evaluate(ui(dialog)+'?.innerText')),{cause:error})});
  };
  const tab=name=>hit(name,ribbon+'[data-office-tab='+name+']');
  const action=label=>hit(label,ribbon+'button[aria-label="'+label+'"]:not(:disabled)');
  const undo=()=>changed(()=>hit('undo one action','.office-quick-actions button[aria-label="撤销"]:not(:disabled)'));
  const close=async()=>{
    await key('Escape',27);
    await until(()=>evaluate('!'+ui(dialog)),'wizard closed');
  };
  const fx=()=>mouseClick('.worksheet-formula .sheet-fx');
  const openers=[fx,async()=>{await tab('formulas');await action('插入函数')},async()=>{await mouseClick(cell(await read(names)));await key('F3',114,8)}];
  const file=join(project,fixture);
  writeFileSync(file,withFormulas(readFileSync(file),[...samples,['J61','NOLOCAL(C5)','n','37','37']]));
  await resize(1510,920);
  await openOffice(fixture,grid);
  await edit();
  await select('C5');
  await changed(()=>pressEnter(bar,'20'));
  const original=await status();
  for(const open of openers) {
    await select('I5');
    await open();
    await wait(dialog+' .sheet-function-search');
    await fill('.sheet-function-search','MAXIFS');
    assert.equal(await read('.sheet-function-matches'),'MAXIFS');
    await close();
    assert.equal(await read(bar),'');
    await select('H5');
    assert.equal(await read(bar),'=MAXIFS(C4:C7,D4:D7,"Pending")');
    await open();
    await value('20');
    assert.deepEqual(await Promise.all([1,2,3].map(i=>read(arg(i)))),['C4:C7','D4:D7','"Pending"']);
    await close();
    assert.equal(await read(names),'H5');
  }
  assert.equal((await status()).revision,original.revision);
  passed('XLSX-F-035','XLSX-F-043');
  await fx();
  await value('20');
  const previews=await evaluate('Array.from(document.querySelectorAll(".sheet-function-row output"),x=>x.textContent)');
  assert.match(previews[0],/17.*20.*18.2.*18.8/u);
  assert.match(previews[1],/Reviewed.*Pending/u);
  assert.equal(previews[2],'"Pending"');
  await shot('xlsx-f038-arguments');
  await fill(arg(3),'"Pending');
  await wait(result+'[data-state="warning"]');
  await wait(arg(3)+'[aria-invalid=true]');
  assert.ok(await evaluate(ui(dialog+' button.primary')+'.disabled'));
  assert.equal((await status()).revision,original.revision);
  await fill(arg(3),'"Pending"');
  const more=async()=>{
    await mouseClick(arg(3));
    await key('Tab',9);
    await wait(arg(5));
    await value('20');
    await fill(arg(4),'C4:C7');
    await fill(arg(5),'"<19"');
    await value('18.2');
  };
  await more();
  await shot('xlsx-f039-criteria');
  await close();
  assert.equal(await read(bar),'=MAXIFS(C4:C7,D4:D7,"Pending")');
  await fx();
  await more();
  await changed(()=>mouseClick(dialog+' button.primary'));
  assert.equal(await read(bar),'=MAXIFS(C4:C7,D4:D7,"Pending",C4:C7,"<19")');
  await undo();
  await select('H5');
  assert.equal(await read(bar),'=MAXIFS(C4:C7,D4:D7,"Pending")');
  passed('XLSX-F-038','XLSX-F-039','XLSX-F-042');
  await select('H4');
  await fx();
  await value('38.2');
  const pick=dialog+' .sheet-function-row:nth-child(3) button';
  await fill(arg(3),'C4:C6');
  await mouseClick(pick);
  await mouseClick(cell('C4'));
  await key('Escape',27);
  assert.equal(await read(arg(3)),'C4:C6');
  await mouseClick(pick);
  const from=await mousePoint(cell('C4')),to=await mousePoint(cell('C7'));
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...from,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...to,button:'left',buttons:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...to,button:'left',clickCount:1});
  await frames();
  await shot('xlsx-f040-pick');
  await key('Enter',13);
  assert.deepEqual(await Promise.all([1,2,3].map(i=>read(arg(i)))),['D4:D7','"Pending"','C4:C7']);
  await value('38.2');
  await close();
  assert.equal(await read(names),'H4');
  passed('XLSX-F-040');
  await select('H61');
  assert.equal(await evaluate(ui(cell('H61'))+'.textContent.trim()'),'37');
  await select('J61');
  await wait(cell('J61')+' [data-formula-cache-state="cached"]');
  await wait('.worksheet-formula .sheet-calculation-issue:not([hidden])');
  await checkAnnouncement('J61',/上次结果，未重算/u);
  await fx();
  await wait(result+'[data-state="warning"]');
  assert.match(await evaluate(ui(result)+'.textContent'),/NOLOCAL/u);
  await close();
  assert.equal(await evaluate('document.querySelectorAll(".worksheet-calculation-status[data-state=unavailable]").length'),1);
  await mouseClick('.worksheet-calculation-status[data-state="unavailable"]');
  await wait('[role=menuitem][aria-label*="Review!J61"]');
  await shot('xlsx-f005-pending');
  await key('Escape',27);
  await select('I5');
  await changed(()=>pressEnter(bar,'=NOLOCAL(C5)'));
  await wait(cell('I5')+' [data-formula-cache-state="pending"]');
  await select('I5');
  await checkAnnouncement('I5',/未计算，无缓存/u);
  assert.match(await evaluate(ui('.worksheet-formula .sheet-calculation-issue')+'.title'),/NOLOCAL/u);
  await shot('xlsx-f002-no-cache');
  await undo();
  passed('XLSX-F-001','XLSX-F-002','XLSX-F-005');
  const pkg='.workbook-package-dialog[open] ';
  await hit('file menu','.document-ribbon:not([hidden]) .office-file-menu');
  await hit('inspect workbook package','[role=menuitem][aria-label="检查工作簿封装"]');
  await hit('extension list',pkg+'[data-workbook-package-section="extensions"]');
  const jump=pkg+'[data-function-support="recalculate"] button[aria-label*="Review!H5"]';
  await wait(jump);
  await shot('xlsx-f061-extension');
  await hit('go to actual formula',jump);
  await wait(cell('H5')+'.worksheet-active-cell');
  await frames();
  assert.equal(await read(bar),'=MAXIFS(C4:C7,D4:D7,"Pending")');
  passed('XLSX-F-061');
  await toggleMax(false);
  const {createXlsxDocumentSession}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
  const shiftPath=join(project,shifts);
  const sample=createXlsxDocumentSession(shifts,readFileSync(shiftPath));
  const audited=sample.ast().workbook.sheets.find(s=>s.name==='Audited shifts');
  sample.apply({kind:'workbook.copySheet',sheetId:audited.id,name:'Filtered'});
  const copy=sample.ast().workbook.sheets.find(s=>s.name==='Filtered');
  sample.apply({kind:'sheet.setAutoFilterColumn',sheetId:copy.id,reference:'A1:B4',columnId:0,
    criteria:{kind:'values',values:['Evening','Reserve'],blank:false}});
  writeFileSync(shiftPath,sample.save());
  sample.close();
  await openOffice(shifts,grid);
  await gridValue('Audited shifts','A1');
  await edit();
  await gridValue('Audited shifts','A1');
  await select('B5');
  const sum=async (name,formula='=SUM(B2:B4)')=>{
    await tab(name);
    await action('自动求和');
    await until(async()=>await read(bar)===formula,'proposed B2:B4');
    assert.equal(await evaluate(ui(bar)+'.value.substring('+ui(bar)+'.selectionStart,'+ui(bar)+'.selectionEnd)'),'B2:B4');
  };
  await sum('home');
  await shot('xlsx-f049-sum');
  await call('Input.insertText',{text:'B2:B3'});
  assert.equal(await read(bar),'=SUM(B2:B3)');
  await key('Escape',27);
  assert.equal(await read(bar),'');
  await sum('formulas');
  await changed(()=>key('Enter',13));
  assert.equal(await read(names),'B6');
  await select('B5');
  assert.equal(await read(bar),'=SUM(B2:B4)');
  assert.equal(await evaluate(ui(cell('B5'))+'.textContent.trim()'),'50');
  await undo();
  await select('B5');
  assert.equal(await read(bar),'');
  passed('XLSX-F-048','XLSX-F-049');
  const before=await status();
  await fx();
  await fill('.sheet-function-search','SUMIF');
  await mouseClick(dialog+' button.primary');
  await wait(arg(3));
  await fill(arg(1),'B2:B4');
  await fill(arg(2),'">0"');
  await mouseClick(pick);
  await mouseClick('.worksheet-tab[aria-label="Dispatch shifts"]');
  await wait('.worksheet-tab[aria-label="Dispatch shifts"][aria-selected="true"]');
  await wait(cell('B2'));
  await frames();
  await mouseClick(cell('B2'));
  await key('Enter',13);
  assert.equal(await read(arg(3)),"'Dispatch shifts'!B2");
  await close();
  await wait('.worksheet-tab[aria-label="Audited shifts"][aria-selected="true"]');
  await wait(cell('B5')+'.worksheet-active-cell');
  assert.equal(await read(names),'B5');
  assert.equal((await status()).revision,before.revision);
  passed('XLSX-F-040-sheet');
  await gridValue('Filtered','A1','Shift');
  await select('B5');
  await sum('home','=SUBTOTAL(9,B2:B4)');
  await shot('xlsx-f049-filter');
  await changed(()=>key('Enter',13));
  await gridValue('Filtered','B5','35');
  await undo();
  await select('B5');
  assert.equal(await read(bar),'');
  passed('XLSX-F-049-filter');
}
