import assert from 'node:assert/strict';
import {copyFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';

const source='xlsx-104-worksheet-copy-source.xlsx';
const destination='xlsx-104-worksheet-copy-target.xlsx';
export const xlsxWorksheetTransferFixtures=[source,destination];
const grid='.worksheet-grid:not([hidden])';
const nameBox='.worksheet-formula-editing > input:first-child';
const formulaField='.worksheet-formula-editing > input:last-child';
const cell=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
const tab=name=>'.worksheet-tab[aria-label='+JSON.stringify(name)+']';
const item=name=>'[role=menuitem][aria-label='+JSON.stringify(name)+']';
const sheet='workbook:sheet:3';
const newTitle='Local readings (2)';
const clipboardMarker='Draft inspection copied without saving origin';

export async function checkXlsxWorksheetTransfer({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,hit,resize,
  project,savedChecklistSamples,host,call,pressEnter,mouseClick,ui,passed}) {
  const wait=(selector,caption)=>until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const visible=(ref,value)=>until(()=>evaluate(ui(cell(ref))+'?.textContent.trim() === '+JSON.stringify(value)),ref+' renders '+value);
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
  const point=await evaluate(`(() => {const r=${ui(tab('Local readings'))}.getBoundingClientRect(); return {x:r.left+r.width/2,y:r.top+r.height/2};})()`);
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...point,button:'right',buttons:2,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...point,button:'right',clickCount:1});
  await clickReady(item('复制到其他工作簿'),'copy worksheet to a real second file');
  const picker='.path-picker[open]';
  const address=picker+' .path-picker-toolbar input';
  await wait(address,'managed destination workbook chooser is available');
  await evaluate(`(() => { const address=${ui(address)}; address.value=${JSON.stringify(project)}; address.form.requestSubmit() })()`);
  const targetRow=picker+' .path-picker-row[data-path='+JSON.stringify(targetFile)+']';
  await wait(targetRow,'destination workbook is listed in the picker');
  await evaluate(ui(targetRow)+'.scrollIntoView({block:"nearest"})');
  await clickReady(targetRow,'destination workbook exists in the picker');
  await clickReady(picker+' .path-picker-accept','copy into the selected destination workbook');
  await wait('.tab[data-active=true] button[aria-label='+JSON.stringify(destination)+']','destination workbook opens after the native copy');
  assert.notEqual(await activeDocument(),originId);
  assert.deepEqual(readFileSync(originFile),original);
  assert.deepEqual(readFileSync(targetFile),unmodifiedTarget);
  await showSheet(newTitle);
  await verifiedDestination();
  await shot('xlsx-104-copied-worksheet-and-chart-before-save');
  await saveDocument();
  const target=readFileSync(targetFile);
  const parts=unzipSync(target);
  assert.ok(Object.keys(parts).some(name=>name.endsWith('/chart1-import-3.xml')));
  assert.ok(Object.keys(parts).some(name=>name.endsWith('/comment1-import-3.xml')));
  assert.deepEqual(readFileSync(originFile),original);
  await reopenSavedOffice(destination,grid);
  await showSheet('Existing totals');
  await visible('B2','150');
  await showSheet(newTitle);
  await verifiedDestination();
  await shot('xlsx-104-native-copied-worksheet-reopened');
  if(savedChecklistSamples) copyFileSync(targetFile,join(savedChecklistSamples,'xlsx104-native-copied-worksheet-reopened.xlsx'));
  passed('XLSX-E111');
}
