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

const source='xlsx-104-worksheet-copy-source.xlsx';
const destination='xlsx-104-worksheet-copy-target.xlsx';
export const xlsxWorksheetTransferFixtures=[source,destination];
const grid='.worksheet-grid:not([hidden])';
const nameBox='.worksheet-formula-editing > input:first-child';
const formulaField='.worksheet-formula-editing > .worksheet-formula-input';
const cell=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
const tab=name=>'.worksheet-tab[aria-label='+JSON.stringify(name)+']';
const item=name=>'[role=menuitem][aria-label='+JSON.stringify(name)+']';
const sheet='workbook:sheet:3';
const newTitle='Local readings (2)';
const clipboardMarker='Draft inspection copied without saving origin';

export async function checkXlsxWorksheetTransfer({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,hit,resize,
  project,savedChecklistSamples,host,call,pressEnter,mouseClick,mousePoint,ui,passed,valueOf},viaDialog=false) {
  const wait=(selector,caption)=>until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const visible=(ref,value)=>until(()=>evaluate(ui(cell(ref))+'?.textContent.trim() === '+JSON.stringify(value)),ref+' renders '+value);
  async function clickReady(selector,caption) {
    await until(()=>evaluate(`new Promise(resolve=>{
      const entry=${ui(selector)};
      if(entry?.closest(".path-picker"))entry.scrollIntoView({block:"center"});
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
  async function select(ref) {
    await wait(nameBox,'name box is available');
    await pressEnter(nameBox,ref);
    await wait(cell(ref)+'.worksheet-active-cell','worksheet selected '+ref);
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  }
  async function showSheet(name) {
    await clickReady(tab(name),name+' tab');
    await wait(tab(name)+'[aria-selected=true]',name+' selected');
  }
  const verifiedDestination=async()=> {
    await visible('A1','Reservoir 104 inspection');
    await visible('B5','24.0 kPa');
    await visible('E4','2026-01-01');
    await visible('E8','36');
    await visible('E9','54');
    await visible('A12',clipboardMarker);
    await wait(grid+' .worksheet-drawing .office-chart','native chart from the copied worksheet is rendered');
    await wait(cell('C4')+' .worksheet-review-marker[data-annotation=note]','native note marker is visible in the copied worksheet');
    assert.equal(await evaluate('getComputedStyle('+ui(cell('B5'))+').backgroundColor'),'rgb(255, 225, 168)');
    const result=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'});
    const imported=result.content.workbook.sheets.find(item=>item.id===sheet);
    assert.equal(imported.tables[0].name,'OutletReadings_2');
    assert.equal(imported.dataValidations[0].ranges.join(' '),'C4:C6');
    assert.deepEqual(imported.drawings[0].chart.plots[0].series[0].values,[12,24,18]);
  };

  const originFile=join(project,source);
  const targetFile=join(project,destination);
  const original=readFileSync(originFile);
  const unmodifiedTarget=readFileSync(targetFile);
  await resize(1740,1000);
  await openOffice(source,grid);
  await visible('A1','Reservoir 104 inspection');
  const originId=await activeDocument();
  await hit('enter worksheet edit mode','.document-mode[aria-label="编辑"]');
  await select('A12');
  await clickReady(formulaField,'the worksheet formula field');
  await call('Input.insertText',{text:clipboardMarker});
  await call('Input.dispatchKeyEvent',{type:'rawKeyDown',key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
  await visible('A12',clipboardMarker);
  const picker='.path-picker[open]';
  const address=picker+' .path-picker-toolbar input';
  const targetRow=picker+' .path-picker-row[data-path='+JSON.stringify(targetFile)+']';
  const copyName = '.form-popover input[aria-label="新工作表名"]';
  const placement = '.form-popover select[aria-label="插入位置"]';
  const visibility = '.form-popover select[aria-label="可见状态"]';
  async function chooseDestination() {
    const revision = String((await host.runtime.dispatch('document.status',{id:originId})).revision);
    await until(()=>evaluate('Boolean('+ui(nameBox)+') && '+ui(grid)+'?.dataset.documentRevision === '+JSON.stringify(revision)),
      'the native source grid and its context actions have reached the current revision');
    const point = await until(()=>mousePoint(tab('Local readings')),'the source worksheet tab is a reachable pointer target');
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...point});
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...point,button:'right',buttons:2,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...point,button:'right',clickCount:1});
    if(viaDialog){
      await clickReady(item('移动或复制工作表…'),'open worksheet transfer settings');
      const dialog='.sheet-tab-dialog[open]';
      const book=dialog+' select[aria-label="工作簿"]';
      await wait(book,'destination selector');
      await valueOf(book,'other');
      const copy=dialog+' input[aria-label="建立副本"]';
      assert.ok(await evaluate('!'+ui(copy)+'.checked&&!'+ui(copy)+'.disabled'));
      await clickReady(copy,'keep the source worksheet');
      await clickReady(dialog+' button[aria-label="确定"]','choose the second workbook');
    }else await clickReady(item('复制到其他工作簿'),'copy worksheet to a real second file');
    await wait(address,'managed destination workbook chooser is available');
    await evaluate(`(() => { const address=${ui(address)}; address.value=${JSON.stringify(project)}; address.form.requestSubmit() })()`);
    await wait(targetRow,'destination workbook is listed in the picker');
    await evaluate(ui(targetRow)+'.scrollIntoView({block:"center"})');
    await clickReady(targetRow,'destination workbook exists in the picker');
    await clickReady(picker+' .path-picker-accept','open the copy settings for the selected workbook');
    await wait(copyName,'the new name and insertion settings are visible before a native copy');
  }
  await chooseDestination();
  assert.equal(await evaluate(ui(copyName)+'.value'),newTitle);
  assert.equal(await evaluate(ui(visibility)+'.value'),'visible');
  await valueOf(copyName,'Local readings');
  assert.equal(await evaluate(ui(copyName)+'.value'),'Local readings');
  await hit('attempt to copy with a conflicting name','.form-popover button[type=submit]');
  await until(()=>evaluate(ui('#notice')+'?.textContent.includes("唯一")'),'destination name conflict preserves the preview');
  for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await until(()=>evaluate('!'+ui(copyName)),'cancel leaves the copy preview');
  assert.equal(await activeDocument(),originId);
  assert.deepEqual(readFileSync(originFile),original);
  assert.deepEqual(readFileSync(targetFile),unmodifiedTarget);
  await chooseDestination();
  assert.equal(await evaluate(ui(copyName)+'.value'),newTitle);
  await valueOf(placement,'0');
  await shot('xlsx-visual-120-destination-name-insertion-and-visibility');
  await hit('confirm the preview into the selected position','.form-popover button[type=submit]');
  await wait('.tab[data-active=true] button[aria-label='+JSON.stringify(destination)+']','destination workbook opens after the native copy');
  assert.notEqual(await activeDocument(),originId);
  assert.deepEqual(readFileSync(originFile),original);
  assert.deepEqual(readFileSync(targetFile),unmodifiedTarget);
  const copiedBook = (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.workbook;
  assert.equal(copiedBook.sheets[0].name,newTitle);
  assert.ok(copiedBook.definedNameEntries?.some(item=>item.scopeSheetId===sheet && item.name==='StationPressure'
    && item.formula==="'Local readings (2)'!$B$4:$B$6"));
  await showSheet(newTitle);
  await verifiedDestination();
  await shot('xlsx-104-copied-worksheet-and-chart-before-save');
  await hit('undo the copy in the destination only','button[aria-label="撤销"]:not(:disabled)');
  await until(()=>evaluate('!'+ui(tab(newTitle))), 'undo removes the copied sheet');
  await showSheet('Existing totals');
  await visible('B2','150');
  await hit('redo restoring the imported worksheet','button[aria-label="重做"]:not(:disabled)');
  await showSheet(newTitle);
  await verifiedDestination();
  await saveDocument();
  const target=readFileSync(targetFile);
  const parts=unzipSync(target);
  assert.ok(Object.keys(parts).some(name=>name.endsWith('/chart1-import-1.xml')));
  assert.ok(Object.keys(parts).some(name=>name.endsWith('/comment1-import-1.xml')));
  assert.deepEqual(readFileSync(originFile),original);
  await reopenSavedOffice(destination,grid);
  await showSheet('Existing totals');
  await visible('B2','150');
  await showSheet(newTitle);
  await verifiedDestination();
  await shot('xlsx-104-native-copied-worksheet-reopened');
  if(savedChecklistSamples) copyFileSync(targetFile,join(savedChecklistSamples,'xlsx104-native-copied-worksheet-reopened.xlsx'));
  const openedTarget = await activeDocument();
  const status = id=>host.runtime.dispatch('document.status',{id});
  const targetBook = async()=> (await host.runtime.dispatch('document.preview',{id:openedTarget,view:'workbench'})).content.workbook;
  const sourceTab = '.tab button.title[aria-label='+JSON.stringify(source)+']';
  await hit('return to the live source workbook',sourceTab);
  await wait(nameBox,'the source workbook restores its own edit tools');
  assert.equal(await activeDocument(),originId);
  await select('A13');
  await pressEnter(formulaField,"='Field notes'!A1");
  await until(async()=> (await host.runtime.dispatch('document.preview',{id:originId,view:'grid',sheet:'workbook:sheet:1',
    rowStart:13,rowCount:1,columnStart:1,columnCount:1})).content.rows[0]?.cells[0]?.formulaBarValue === "='Field notes'!A1",
  'the live source has a genuine dependency on an uncopied sheet');
  const beforeFailure = [await status(originId),await status(openedTarget)];
  await chooseDestination();
  await hit('attempt to copy with the cross-sheet dependency','.form-popover button[type=submit]');
  await until(()=>evaluate(ui('#notice')+'?.textContent.includes("跨表依赖")'),'the rejected dependency has an explicit explanation');
  for (const [index,id] of [originId,openedTarget].entries()) {
    const state = await status(id), before = beforeFailure[index];
    assert.deepEqual([state.revision,state.mode,state.cursor,state.dirty],[before.revision,before.mode,before.cursor,before.dirty]);
  }
  assert.deepEqual(readFileSync(originFile),original);
  assert.deepEqual(readFileSync(targetFile),target);
  await shot('xlsx-visual-120-cross-sheet-dependency-rejected');
  for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await until(()=>evaluate('!'+ui(copyName)),'cancel closes the rejected copy preview');
  await hit('undo the experimental source dependency only','button[aria-label="撤销"]:not(:disabled)');
  await until(async()=> (await status(originId)).cursor===beforeFailure[0].cursor-1,'source workbook restores its prior history position');
  await chooseDestination();
  const hiddenTitle = 'Archived local readings';
  await valueOf(copyName,hiddenTitle);
  await valueOf(placement,'1');
  await valueOf(visibility,'hidden');
  await hit('copy the worksheet in the hidden state at the requested slot','.form-popover button[type=submit]');
  await wait('.tab[data-active=true] button[aria-label='+JSON.stringify(destination)+']','the target activates for the hidden copy');
  const hidden = () => until(async()=>{
    const sheet=(await targetBook()).sheets[1];
    return sheet?.state==='hidden' && sheet.name===hiddenTitle;
  },'native worksheet order and hidden state match the preview');
  await hidden();
  assert.ok(await evaluate('!'+ui(tab(hiddenTitle))));
  await wait('.worksheet-tab[aria-selected=true]','a valid visible worksheet remains active');
  await hit('undo the hidden copy in the destination','button[aria-label="撤销"]:not(:disabled)');
  await until(async()=> !(await targetBook()).sheets.some(item=>item.name===hiddenTitle),'undo removes only the hidden copy');
  await hit('redo the hidden copy in the destination','button[aria-label="重做"]:not(:disabled)');
  await hidden();
  await saveDocument();
  await reopenSavedOffice(destination,grid);
  const diskBook = (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.workbook;
  assert.deepEqual([diskBook.sheets[1].name,diskBook.sheets[1].state],[hiddenTitle,'hidden']);
  assert.ok(await evaluate('!'+ui(tab(hiddenTitle))));
  assert.deepEqual(readFileSync(originFile),original);
  if (savedChecklistSamples) copyFileSync(targetFile,join(savedChecklistSamples,'xlsx-visual-120-hidden-copy-reopened.xlsx'));
  console.log('XLSX-120: positioned visible and hidden copies, external-scope rejection, unchanged source and target on failure, history and native reopen checked.');
  passed('XLSX-E111');
}

export async function checkTabTransfer(ctx){
  await checkXlsxWorksheetTransfer(ctx,true);
  console.log('Verified U-P09 transfer via destination dialog');
}

// Moving uses independent histories. Removal is deferred until the destination
// has saved a confirmed revision, even if the workbook was opened for viewing.
export async function checkTabMove(ctx) {
  const {openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,hit,resize,
    project,savedChecklistSamples,host,call,mouseClick,mousePoint,ui,valueOf}=ctx;
  const wait=sel=>until(()=>evaluate('!!'+ui(sel)+'?.getClientRects().length'),sel);
  const click=async sel=>{
    await wait(sel);
    await until(()=>evaluate('(()=>{const n='+ui(sel)+',b=n.getBoundingClientRect();return !n.disabled&&n.contains(document.elementFromPoint(b.x+b.width/2,b.y+b.height/2))})()'),'reachable '+sel);
    await mouseClick(sel);
  };
  const select=async name=>{
    await click(tab(name));await wait(tab(name)+'[aria-selected=true]');
  };
  const preview=async id=>(await host.runtime.dispatch('document.preview',{id,view:'workbench'})).content.workbook.sheets;
  const names=async id=>(await preview(id)).map(s=>s.name);
  const history=async(label,count,id)=>{
    await hit(label,'.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)');
    await until(async()=> (await names(id)).length===count,label+' to '+count);
    const {revision}=await host.runtime.dispatch('document.status',{id});
    await wait(grid+'[data-document-revision="'+revision+'"]');
  };
  const initial=readFileSync(join(project,source));
  const other=readFileSync(join(project,destination));
  await resize(1740,1000);await openOffice(source,grid);
  await click('.document-mode[aria-label="编辑"]');await wait(nameBox);
  const first=await activeDocument();
  await click('.worksheet-new-tab');await wait(tab('Sheet1')+'[aria-selected=true]');
  await ctx.pressEnter(nameBox,'C4');await wait(cell('C4')+'.worksheet-active-cell');await ctx.pressEnter(formulaField,'381');
  await until(()=>evaluate(ui(cell('C4'))+'?.textContent.trim()==="381"'),'new sheet test value');
  await saveDocument();await wait(tab('Sheet1'));
  const before=readFileSync(join(project,source));assert.notDeepEqual(before,initial);
  const pointer=await mousePoint(tab('Sheet1'));
  for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...pointer,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
  await click(item('移动或复制工作表…'));
  const dialog='.sheet-tab-dialog[open]',picker='.path-picker[open]',book=dialog+' select[aria-label="工作簿"]',copy=dialog+' input[aria-label="建立副本"]';
  await wait(book);await valueOf(book,'other');
  assert.ok(await evaluate('!'+ui(copy)+'.checked&&!'+ui(copy)+'.disabled'));
  assert.match(await evaluate(ui(dialog)+'.innerText'),/先保存目标工作簿/u);
  await shot('xlsx-move-warning');await click(dialog+' button[aria-label="确定"]');
  const address=picker+' .path-picker-toolbar input',row=picker+' .path-picker-row[data-path='+JSON.stringify(join(project,destination))+']';
  await wait(address);
  await evaluate(`(()=>{const a=${ui(address)};a.value=${JSON.stringify(project)};a.form.requestSubmit()})()`);
  await wait(row);await evaluate(ui(row)+'.scrollIntoView({block:"center"})');
  await click(row);await click(picker+' .path-picker-accept');
  const accept='.form-popover button[type=submit]',position='.form-popover select[aria-label="插入位置"]';
  await wait(position);await valueOf(position,'0');assert.match(await evaluate(ui(accept)+'.innerText'),/保存目标并移动/u);
  await shot('xlsx-move-confirm');await click(accept);
  await wait('.tab[data-active=true] button[aria-label='+JSON.stringify(destination)+']');
  const second=await activeDocument();
  assert.notEqual(first,second);
  assert.deepEqual(await names(second),['Sheet1','Local readings','Existing totals']);
  assert.deepEqual(await names(first),['Local readings','Field notes']);
  assert.deepEqual(readFileSync(join(project,source)),before);
  assert.notDeepEqual(readFileSync(join(project,destination)),other);
  const checkMoved=async()=>{
    await select('Sheet1');await until(()=>evaluate(ui(cell('C4'))+'?.textContent.trim()==="381"'),'destination C4=381');
  };
  await checkMoved();await history('撤销',2,second);await history('重做',3,second);await checkMoved();
  assert.equal((await host.runtime.dispatch('document.status',{id:second})).dirty,false);
  await reopenSavedOffice(destination,grid);await checkMoved();await shot('xlsx-move-destination-reopened');
  await hit('return to the original workbook','.tab button.title[aria-label='+JSON.stringify(source)+']');
  await wait(nameBox);assert.equal(await activeDocument(),first);
  await history('撤销',3,first);await checkMoved();await history('重做',2,first);
  await saveDocument();await reopenSavedOffice(source,grid);
  assert.deepEqual(await names(await activeDocument()),['Local readings','Field notes']);await shot('xlsx-move-source-reopened');
  if(savedChecklistSamples)for(const name of [source,destination])copyFileSync(join(project,name),join(savedChecklistSamples,'moved-'+name));
  console.log('Verified U-P09 both source and destination were saved and reopened, destination C4=381, independent undo/redo');
}
