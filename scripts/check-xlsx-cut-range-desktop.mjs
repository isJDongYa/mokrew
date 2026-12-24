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

const fixture='xlsx-68-native-cut-reference-routing.xlsx';
export const xlsxCutRangeFixtures=[fixture];
const grid='.worksheet-grid:not([hidden])';
const name='.worksheet-formula-editing > input:first-child';
const cutButton='.document-ribbon button[aria-label="剪切选区"]';
const tab=title=>'.worksheet-tab[aria-label='+JSON.stringify(title)+']';
const cell=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
const marker='web application/x-mokrew-sheet-selection';
const sourceTitle='Intake calibration';
const destinationTitle="Line 2's reserves";
const sourceId='workbook:sheet:1';
const reportId='workbook:sheet:2';
const destinationId='workbook:sheet:3';

export async function checkXlsxCutRange({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,hit,resize,
  project,savedChecklistSamples,host,call,pressEnter,mouseClick,ui,passed}) {
  const wait=(selector,caption)=>until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const show=(ref,value)=>until(()=>evaluate(ui(cell(ref))+'?.textContent.trim() === '+JSON.stringify(value)),ref+' displays '+value);
  const frame=()=>evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  const native=async sheet=>{
    const result=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet,
      rowStart:1,columnStart:1,rowCount:12,columnCount:8});
    return Object.fromEntries(result.content.rows.flatMap(row=>row.cells.map(cell=>[cell.ref,cell])));
  };
  async function select(ref) {
    await pressEnter(name,ref);
    await wait(cell(ref.split(':')[0])+'.worksheet-active-cell','active named range '+ref);
    await frame();
  }
  async function shortcut(key) {
    const modifiers=process.platform==='darwin'?4:2;
    await call('Input.dispatchKeyEvent',{type:'rawKeyDown',key,code:'Key'+key.toUpperCase(),modifiers,
      windowsVirtualKeyCode:key.toUpperCase().charCodeAt(0)});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key,code:'Key'+key.toUpperCase(),modifiers});
  }
  let lastMarker;
  async function cut(ref, key=false) {
    await select(ref);
    if(key) await shortcut('x');
    else await mouseClick(cutButton);
    lastMarker=await until(async()=>{
      const value=await evaluate(`navigator.clipboard.read().then(async items=>{
        const item=items.find(item=>item.types.includes(${JSON.stringify(marker)}));
        return item ? (await item.getType(${JSON.stringify(marker)})).text():'';
      })`).catch(()=>'');
      return value && value!==lastMarker ? value:false;
    },'worksheet cut retains a typed source range on the native clipboard');
  }
  async function paste(ref) {
    await select(ref);
    await mouseClick(cell(ref));
    await shortcut('v');
  }
  async function checkFinal() {
    const settled=await native(destinationId);
    assert.equal(settled.C3.rawValue,'4');
    assert.equal(settled.D3.formula,'C3*3');
    assert.equal(settled.D4.formula,"C4*'Intake calibration'!$A$7");
    assert.equal(settled.D4.rawValue,'200');
    assert.equal(settled.D4.style.backgroundColor.toLowerCase(),'#ddefd8');
    assert.equal(settled.A7.rawValue,'999');
    const first=await native(sourceId);
    assert.equal(first.C2.formula,"'Line 2''s reserves'!$C$3");
    assert.equal(first.D2.formula,"SUM('Line 2''s reserves'!C3:C4)");
    assert.equal(first.C3.formula,'"A2"');
    for(const ref of ['A2','B2','A3','B3','D5','E5','D6','E6','A8']) assert.ok(!first[ref]?.occupied,ref+' was cleared');
    assert.equal(first.A9.rawValue,'6');
    assert.equal(first.A10.rawValue,'7');
    assert.equal(first.C8.formula,'A9');
    assert.equal(first.C9.formula,'A10');
    const report=await native(reportId);
    assert.equal(report.A2.formula,"'Line 2''s reserves'!D3");
    assert.equal(report.A2.rawValue,'12');
  }

  await resize(1720,1000);
  await openOffice(fixture,grid);
  await show('B2','12.0 kPa');
  await hit('open the actual worksheet editor','.document-mode[aria-label="编辑"]');
  await wait(name,'worksheet ribbon and formula bar are ready');
  const cutOutline = grid+' .worksheet-copy-outline[data-sheet-copy="cut"]';
  const status = async () => host.runtime.dispatch('document.status',{id:await activeDocument()});
  const original = await status();
  await cut('A2:B3',true);
  await wait(cutOutline,'the cut command outlines the original cells');
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await until(() => evaluate('!'+ui(cutOutline)), 'Escape clears only the transient cut source');
  await show('B2','12.0 kPa');
  assert.equal((await status()).revision,original.revision);
  await cut('A2:B3');
  await show('B2','12.0 kPa');
  await paste('D5');
  await show('E5','12.0 kPa');
  await show('E6','200.0 kPa');
  const moved=await native(sourceId);
  assert.ok(!moved.B2?.occupied);
  assert.equal(moved.E5.formula,'D5*3');
  assert.equal(moved.E6.formula,'D6*$A$7');
  assert.equal(moved.C2.formula,'$D$5');
  assert.equal(moved.D2.formula,'SUM(D5:D6)');
  assert.equal((await native(reportId)).A2.formula,"'Intake calibration'!E5");
  await until(() => evaluate('!'+ui(cutOutline)), 'successful cut and paste consumes the cut source');
  await hit('undo the single move','.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await show('B2','12.0 kPa');
  assert.equal((await native(sourceId)).B2.formula,'A2*3');
  await hit('redo the single move','.office-quick-actions button[aria-label="重做"]:not(:disabled)');
  await show('E5','12.0 kPa');
  await shot('xlsx-68-same-sheet-native-cut');

  await cut('A8:A9',true);
  await paste('A9');
  await show('A9','6');
  await show('A10','7');

  await cut('D5:E6',true);
  await wait(cutOutline,'cut source boundary belongs to the originating worksheet');
  await shot('xlsx-visual-063-cut-source');
  await mouseClick(tab(destinationTitle));
  await show('C3','25');
  await until(() => evaluate('!'+ui(cutOutline)), 'only the originating worksheet displays the cut boundary');
  await mouseClick(tab(sourceTitle));
  await wait(cutOutline,'the cut boundary returns on the originating worksheet');
  await mouseClick(tab(destinationTitle));
  await show('C3','25');
  await paste('C3');
  await show('D3','12.0 kPa');
  await show('D4','200.0 kPa');
  await checkFinal();
  await shot('xlsx-68-cross-sheet-native-cut');
  await saveDocument();
  const saved=join(project,fixture);
  const packageXml=unzipSync(readFileSync(saved));
  const workbook=Buffer.from(packageXml['xl/workbook.xml']).toString();
  assert.match(workbook,/name="FirstIntake">[^<]*Line 2(?:'|&apos;){2}s reserves(?:'|&apos;)!\$C\$3</u);
  for(const page of ['sheet1','sheet2','sheet3']) assert.ok(packageXml['xl/worksheets/'+page+'.xml'].length>0);
  await reopenSavedOffice(fixture,grid);
  await mouseClick(tab(destinationTitle));
  await show('D4','200.0 kPa');
  await checkFinal();
  await shot('xlsx-68-native-cut-reopened');
  await mouseClick(tab(sourceTitle));
  await show('C2','4');
  await show('D2','9');
  if(savedChecklistSamples) copyFileSync(saved,join(savedChecklistSamples,'xlsx68-cut-reference-routing-reopened.xlsx'));
  passed('XLSX-E058');
}
