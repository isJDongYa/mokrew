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

const filename='xlsx-112-native-relative-owners.xlsx';
export const xlsxMovedReferenceFixtures=[filename];
const grid='.worksheet-grid:not([hidden])';
const nameBox='.worksheet-formula-editing > input:first-child';
const cell=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
const tab=name=>'.worksheet-tab[aria-label='+JSON.stringify(name)+']';
const report='workbook:sheet:3';
const split="('Measurement line'!$A$2:$A$2,'Reserve line'!$D$8:$D$9,'Measurement line'!$A$5:$A$6)";
const movedRef="'Reserve line'!$D$8>15";

export async function checkXlsxMovedReferences({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,hit,resize,
  project,savedChecklistSamples,host,call,pressEnter,mouseClick,ui,passed}) {
  const wait=(selector,caption)=>until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const visible=(ref,value)=>until(()=>evaluate(ui(cell(ref))+'?.textContent.trim() === '+JSON.stringify(value)),ref+' renders '+value);
  async function select(ref) {
    await until(()=>evaluate(`new Promise(resolve=>{
      const input=${ui(nameBox)};
      requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(input?.isConnected
        && ${ui(nameBox)}===input && input.getBoundingClientRect().width>0)));
    })`),'worksheet name box is stable');
    await pressEnter(nameBox,ref);
    await wait(cell(ref.split(':')[0])+'.worksheet-active-cell','worksheet selected '+ref);
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  }
  async function showSheet(name) {
    await wait(tab(name),name+' tab is available');
    await mouseClick(tab(name));
    await wait(tab(name)+'[aria-selected=true]',name+' is active');
  }
  const verifyReport=async()=>{
    await visible('A2','20');
    await visible('B2','150');
    await visible('C2','150');
    await wait(grid+' .worksheet-drawing .office-chart','dependent chart was painted from its retained series');
    await wait(cell('A8')+' .worksheet-sparkline','the relocated sparkline data is painted');
    await wait(cell('A5')+` .worksheet-link[data-hyperlink-target=${JSON.stringify("'Reserve line'!D8")}]`,'internal hyperlink destination changed to the moved range');
    const id=await activeDocument();
    const result=await host.runtime.dispatch('document.preview',{id,view:'grid',sheet:report,rowStart:2,columnStart:1,rowCount:1,columnCount:3});
    assert.deepEqual(result.content.rows[0].cells.map(c=>c.formula),["'Reserve line'!$D$8",'SUM('+split+')','SUM(ReadingPoints)']);
    const native=(await host.runtime.dispatch('document.preview',{id,view:'workbench'})).content.workbook.sheets[2];
    assert.deepEqual(native.conditionalFormattingRules[0].formulas,[movedRef]);
    assert.equal(native.dataValidations[0].formula1,movedRef);
    assert.equal(native.sparklines[0].dataFormula,"'Reserve line'!D8:D9");
    assert.deepEqual(native.drawings[0].chart.plots[0].series[0].values,[10,20,30,40,50]);
  };

  await resize(1740,1000);
  await openOffice(filename,grid);
  await visible('A3','20');
  await hit('enter the worksheet editor','.document-mode[aria-label="编辑"]');
  await select('A3:A4');
  await mouseClick('.document-ribbon button[aria-label="剪切选区"]');
  await until(()=>evaluate(`navigator.clipboard.read().then(items=>items.some(item=>item.types.includes('web application/x-mokrew-sheet-selection'))).catch(()=>false)`),
    'cut adds a typed pending move to the clipboard');
  await showSheet('Reserve line');
  await select('D8');
  await mouseClick(cell('D8'));
  const modifiers=process.platform==='darwin'?4:2;
  await call('Input.dispatchKeyEvent',{type:'rawKeyDown',key:'v',code:'KeyV',modifiers,windowsVirtualKeyCode:86});
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:'v',code:'KeyV',modifiers});
  await visible('D8','20');
  await visible('D9','30');
  await showSheet('Field analysis');
  await verifyReport();
  await shot('xlsx-112-cross-sheet-reference-owners');
  await mouseClick(cell('A5')+' .worksheet-link');
  await wait(tab('Reserve line')+'[aria-selected=true]','the live retargeted link navigates to the receiving sheet');
  await wait(cell('D8')+'.worksheet-active-cell','the live retargeted link selects D8');
  await saveDocument();
  const path=join(project,filename);
  const archive=unzipSync(readFileSync(path));
  assert.ok(Buffer.from(archive['xl/charts/chart1.xml']).toString().includes(split));
  await reopenSavedOffice(filename,grid);
  await showSheet('Field analysis');
  await verifyReport();
  await shot('xlsx-112-native-relative-references-reopened');
  if(savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx112-native-moved-references-reopened.xlsx'));
  passed('XLSX-E135');
}
