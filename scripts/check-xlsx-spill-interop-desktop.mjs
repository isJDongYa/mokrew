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
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const name='xlsx-129-native-blocked-spill.xlsx';
const blockedName='xlsx-130-already-blocked-dynamic-array.xlsx';
export const xlsxSpillInteropFixtures=[name,blockedName];
const sheet='Spill Lab';
const grid='.worksheet-grid';
const field=`${grid} td[data-cell="E11"]`;
const nameBox='.worksheet-formula > input:first-child';
const formula='.worksheet-formula-input';

export async function checkXlsxSpillInterop(context){
  const {openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,toggleMax,project,savedChecklistSamples,
    ui,pressEnter,gridValue,resize,passed,activeDocument,host,call,mouseClick}=context;
  const path=join(project,name);
  const original=unzipSync(readFileSync(path));
  const cells=async expected=>{
    for(const [address,value] of Object.entries(expected)) await gridValue(sheet,address,value);
  };
  const blocked={D10:'3',E10:'#SPILL!',E11:'Occupied cell',G10:'#SPILL!',H10:'6',I10:'7',I11:'#SPILL!'};
  const select=async address=>{
    await pressEnter(nameBox,address);
    await until(()=>evaluate(ui(grid+' td.worksheet-active-cell')+'?.dataset.cell === '+JSON.stringify(address)),`select ${address}`);
  };
  const history=caption=>hit(caption,'.office-quick-actions button:not(:disabled)[aria-label='+JSON.stringify(caption)+']');
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  await resize(1540,920);
  await openOffice(name,grid);
  await cells({D10:'1',E10:'50',E11:'Occupied cell',G10:'50',H10:'2',I10:'7',I11:'#SPILL!'});
  await hit('show workbook editing tools','.document-mode[aria-label="编辑"]');
  await until(()=>evaluate('Boolean('+ui(formula+':not([readonly]):not(:disabled)')+')'),'enable the native formula bar');
  await select('D10');
  await pressEnter(formula,'3');
  await cells(blocked);
  await history('撤销');
  await cells({D10:'1',E10:'50',E11:'Occupied cell'});
  await history('重做');
  await cells(blocked);
  await shot('checklist-xlsx-129-native-blocked-spill');
  await saveDocument();
  const result=readFileSync(path);
  const witness=process.env.MOKREW_XLSX_SPILL_EXCEL_WITNESS;
  if(witness) assert.deepEqual(result,readFileSync(witness),'desktop save must byte-match the verified Excel workbook');
  const saved=unzipSync(result);
  for(const [part,content] of Object.entries(original)) {
    if (!['xl/workbook.xml','xl/worksheets/sheet1.xml'].includes(part)) assert.deepEqual(saved[part],content,part);
  }
  const xml=new TextDecoder().decode(saved['xl/worksheets/sheet1.xml']);
  assert.match(xml,/<c r="E10" cm="1"><f t="array" ref="E10">IF\(D10=1,50,\{50;60;70\}\)<\/f><\/c>/u);
  assert.match(xml,/<c r="G10"><f>E10<\/f><\/c>/u);
  assert.match(xml,/<c r="H10"><f>D10\*2<\/f><v>6<\/v><\/c>/u);
  await reopenSavedOffice(name,grid);
  await cells(blocked);
  await select('E10');
  await hit('show the occupied cell after reopening','.worksheet-formula button[aria-label="查看占用溢出区的单元格"]:not([hidden])');
  await until(()=>evaluate('Boolean('+ui(field+'[data-spill-blocker]')+')'),'mark the occupied E11 cell');
  assert.equal(await evaluate(ui(field+'[data-spill-blocker]')+'?.title'), 'E11');
  await shot('checklist-xlsx-129-spill-reopened-and-blocker');
  passed('XLSX-R414');
  await toggleMax(false);
  if(savedChecklistSamples){
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,'xlsx-129-native-interoperable-spill-reopened.xlsx'));
  }
  console.log(witness ? 'XLSX-V016 mokrew desktop matched the Excel-verified workbook and reopened both spill errors.'
    : 'XLSX-V016 mokrew desktop reopened both spill errors after native save.');

  await openOffice(blockedName,grid);
  const blockedPath=join(project,blockedName);
  const excelInput=process.env.MOKREW_XLSX_SPILL_EXCEL_BLOCKED;
  if(excelInput) assert.deepEqual(readFileSync(blockedPath),readFileSync(excelInput),'Mokrew and Excel must open identical blocked bytes');
  await cells(blocked);
  await shot('checklist-xlsx-130-initial-spill-blocked');
  await hit('edit the file with a preexisting spill error','.document-mode[aria-label="编辑"]');
  await select('E11');
  await until(()=>evaluate('Boolean('+ui(formula+':not([readonly])')+')'),'allow editing the occupied cell');
  const blockedBefore = await status();
  await pressEnter(formula,'');
  const restored={D10:'3',E10:'50',E11:'60',E12:'70',G10:'50',H10:'6',I10:'7',I11:'#SPILL!'};
  try { await cells(restored) }
  catch(error) {
    const id = await activeDocument();
    const preview = (await host.runtime.dispatch('document.preview',{id,view:'grid',sheet:'workbook:sheet:1',
      rowStart:10,rowCount:3,columnStart:4,columnCount:3})).content.rows;
    throw new Error(error.message+' · '+JSON.stringify({revision:[blockedBefore.revision,(await status()).revision],
      cells:preview.flatMap(row=>row.cells).map(cell=>[cell.ref,cell.rawValue,cell.formula,cell.textKind]),
      notice:await evaluate(ui('#notice')+'?.textContent'),entry:await evaluate(ui(grid)+'?.dataset.entryMode')}),{cause:error});
  }
  await history('撤销');
  await cells(blocked);
  await history('重做');
  await cells(restored);
  await select('E11');
  await until(()=>evaluate('Boolean('+ui(formula+'[readonly]')+')'),'protect the generated spill follower');
  const inspectOutline=range=>until(()=>evaluate(ui(grid)+'?.dataset.spillRange === '+JSON.stringify(range)),
    'display the active spill boundary '+range);
  await inspectOutline('E10:E12');
  assert.ok(await evaluate(ui(formula)+'.title.includes("E10")'));
  assert.equal(await evaluate(ui(grid+' .worksheet-fill-handle')+'?.hidden'),true,'a generated spill follower exposes no fill target');
  const protectedRevision=(await status()).revision;
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:'F2',code:'F2',windowsVirtualKeyCode:113});
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:'F2',code:'F2',windowsVirtualKeyCode:113});
  await call('Input.insertText',{text:'999'});
  assert.equal((await status()).revision,protectedRevision);
  await cells({E11:'60'});
  await hit('show native clipboard actions','[role=tab][aria-label="开始"]');
  await select('G10');
  await mouseClick('.document-ribbon button[aria-label="复制选区"]');
  await until(()=>evaluate('Boolean('+ui('.worksheet-copy-outline')+')'),'copy the native cached result from G10');
  await select('E11');
  const beforePaste = (await status()).revision;
  const modifier = process.platform === 'darwin' ? 4 : 2;
  for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'v',code:'KeyV',windowsVirtualKeyCode:86,modifiers:modifier});
  await until(()=>evaluate(ui('#notice')+'?.textContent.includes("E10:E12")'),'reject a full native paste into a spill follower');
  assert.equal((await status()).revision,beforePaste);
  await cells(restored);
  for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await hit('return from the generated result to the source','.worksheet-formula button[aria-label="定位溢出源"]:not([hidden])');
  await until(()=>evaluate(ui(grid+' td.worksheet-active-cell')+'?.dataset.cell === "E10"'),'the spill owner button jumps to its source');
  await inspectOutline('E10:E12');
  await shot('xlsx-visual-052-calculated-spill-outline');
  await select('D10');
  await pressEnter(formula,'1');
  await cells({D10:'1',E10:'50',E11:'',E12:''});
  await select('E10');
  await inspectOutline('E10');
  await history('撤销');
  await cells(restored);
  await saveDocument();
  const repaired=readFileSync(blockedPath);
  const excelRepair=process.env.MOKREW_XLSX_SPILL_EXCEL_REPAIRED;
  if(excelRepair) assert.deepEqual(repaired,readFileSync(excelRepair),'desktop repair must match the Excel-verified bytes');
  await reopenSavedOffice(blockedName,grid);
  await cells(restored);
  await select('E11');
  await inspectOutline('E10:E12');
  await shot('checklist-xlsx-130-reopened-spill-repaired');
  await toggleMax(false);
  if(savedChecklistSamples) {
    copyFileSync(blockedPath,join(savedChecklistSamples,'xlsx-130-spill-cleared.xlsx'));
  }
  if(excelInput && excelRepair) passed('XLSX-V016','XLSX-V508','XLSX-V512','XLSX-V517','XLSX-V518','XLSX-V519');
}
