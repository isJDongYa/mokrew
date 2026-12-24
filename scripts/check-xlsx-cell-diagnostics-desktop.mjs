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
import { pathToFileURL } from 'node:url';
import { strFromU8,unzipSync } from 'fflate';

const filename='xlsx-95-cell-style-diagnostics.xlsx';
const grid='.worksheet-grid:not([hidden])';
const cell=address=>grid+' td[data-cell='+JSON.stringify(address)+']';
const sheetLabel='Supply intake';
const marker=' .worksheet-style-diagnostic';
export const xlsxCellDiagnosticFixtures=[filename];
const formulaFixture='xlsx-05-formula-references-and-errors.xlsx';
export const xlsxErrorMarkerFixtures=[formulaFixture];

export async function checkXlsxErrorMarkers({activeDocument,call,evaluate,gridValue,hit,host,mouseClick,openOffice,
  pressEnter,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until}) {
  const name='.worksheet-formula-editing > input:first-child';
  const address=cell('C10');
  const error=address+' button.worksheet-error-check';
  const note=address+' button.worksheet-review-marker[data-annotation="note"]';
  const button=title=>'.document-ribbon button[aria-label='+JSON.stringify(title)+']:not(:disabled)';
  const tab=title=>'.document-ribbon [role=tab][aria-label='+JSON.stringify(title)+']';
  const menu=title=>'[role=menuitem][aria-label='+JSON.stringify(title)+']';
  const wait=(selector,description)=>until(()=>evaluate('Boolean('+ui(selector)+')'),description);
  const status = async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const read=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:'workbook:sheet:1',
    rowStart:9,rowCount:3,columnStart:2,columnCount:3})).content.rows.flatMap(row=>row.cells);
  const key=async(key,number)=>{
    for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode:number});
  };
  await resize(1650,950);
  await openOffice(formulaFixture,grid);
  await gridValue('Calculations','C10','#DIV/0!');
  await wait(error,'the native calculation error already has an accessible control in the reader');
  await hit('edit the native formula workbook copy','.document-mode[aria-label="编辑"]');
  await wait(name,'the error workbook is in edit mode');
  await pressEnter(name,'C10');
  await wait(address+'.worksheet-active-cell','the note, fill and warning all target the original error cell');
  await hit('show the Review ribbon',tab('审阅'));
  await hit('add a separate authored note',button('新建批注'));
  const panel='.sheet-review';
  await wait(panel+' textarea','the note editor opens');
  await call('Input.insertText',{text:'Keep the warning and the note visible.'});
  await hit('save the worksheet note',panel+' button[type=submit]:not(:disabled)');
  await wait(panel+' .sheet-review-note','the note is stored separately from the formula');
  await hit('close the note editor',panel+' header button');
  await hit('show the Home format tools',tab('开始'));
  await hit('open workbook fill colors',button('填充颜色'));
  await hit('author a red warning fill','.sheet-color-palette [data-color-choice="rgb:FFC00000"]');
  await until(async()=>(await read()).find(record=>record.ref==='C10')?.style?.backgroundColor==='#C00000',
    'the warning cell is painted by its authored fill');
  // The AST can already contain the fill while the ribbon is still bound to
  // the previous revision. Wait for the selected cell's actual new paint.
  await until(()=>evaluate(ui(address+'.worksheet-active-cell')+'?.style.backgroundColor === "rgb(192, 0, 0)"'),
    'the red fill reaches the selected C10 in the grid');
  await hit('add a native cell border',button('边框'));
  await until(async()=>{
    const style=(await read()).find(record=>record.ref==='C10')?.style;
    return ['Top','Right','Bottom','Left'].every(edge=>style?.['border'+edge]==='1px solid #000000');
  },'the authored warning cell has a native border on all four sides');
  await wait(note,'the note still has its physical corner marker');
  await wait(error,'the authored fill and border still show the independent formula error control');
  assert.ok(await evaluate(`(() => {
    const warn=${ui(error)}, comment=${ui(note)},bounds=warn.getBoundingClientRect(),end=comment.getBoundingClientRect();
    const glyph=getComputedStyle(warn,'::after');
    return bounds.right<end.left&&glyph.clipPath.startsWith('polygon')&&glyph.backgroundColor!==
      getComputedStyle(warn.closest('td')).backgroundColor;
  })()`));
  await shot('xlsx-visual-091-warning-note-and-authored-styles');
  const before=await read(),initial=await status();
  await mouseClick(error);
  await wait(menu('公式除以零或空白值'),'the error explains its native calculation cause');
  await mouseClick(menu('编辑单元格'));
  await until(()=>evaluate(ui(grid)+'?.dataset.entryMode === "edit"'),'the error’s editable fix enters the same formula cell');
  await key('Escape',27);
  assert.equal((await status()).revision,initial.revision);
  await mouseClick(error);
  await mouseClick(menu('忽略此错误检查'));
  await until(()=>evaluate('!'+ui(error)+' && Boolean('+ui(note)+')'),'ignoring the warning retains the authored note');
  assert.deepEqual(await read(),before);
  const history=label=>hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  await history('撤销');
  await wait(error,'undo restores the error check triangle');
  await history('重做');
  await until(()=>evaluate('!'+ui(error)),'redo restores the native ignore flag');
  await saveDocument();
  await reopenSavedOffice(formulaFixture,grid);
  await gridValue('Calculations','C10','#DIV/0!');
  await wait(note,'the saved note reopens at the error cell');
  assert.equal(await evaluate('Boolean('+ui(error)+')'),false);
  const persisted=await read();
  assert.deepEqual(persisted,before);
  const path=join(project,formulaFixture), parts=unzipSync(readFileSync(path));
  assert.match(strFromU8(parts['xl/worksheets/sheet1.xml']),/<(?:\w+:)?ignoredError\b(?=[^>]*sqref="C10")(?=[^>]*evalError="1")/u);
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-visual-091-ignored-calculation-warning.xlsx'));
  console.log('XLSX-091: distinguishable error and note corners on a red native fill, error reason and edit affordance, ignore history and file reopen.');
}

export async function checkXlsxCellDiagnostic({openOffice,reopenSavedOffice,saveDocument,evaluate,until,hit,pressEnter,gridValue,
  tree,project,ui,resize,shot,passed,savedChecklistSamples}) {
  const runtime=join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(runtime).href);
  const path=join(project,filename);
  const expected={
    A4:{code:'invalid-style-index',value:'799',styleCount:5,fallback:4},
    B5:{code:'invalid-style-index',value:'invalid',styleCount:5,fallback:0},
  };
  const source=readFileSync(path);
  const verify=bytes=>{
    const book=open(path,bytes);
    const sheet=book.ast().worksheets.get('workbook:sheet:2');
    assert.ok(!sheet.opaqueSource);
    assert.deepEqual(Object.fromEntries(sheet.cells.filter(cell=>cell.styleDiagnostic).map(cell=>[cell.reference,cell.styleDiagnostic])),expected);
    assert.equal(sheet.cellPresentations.get('A4').effectiveStyleIndex,4);
    assert.equal(sheet.cellPresentations.get('B5').effectiveStyleIndex,0);
    assert.equal(sheet.cells.find(c=>c.reference==='C6').styleIndex,1);
    const value=sheet.cells.find(c=>c.reference==='E12').content.value;
    book.close();
    return value;
  };
  const render=async()=>{
    await gridValue(sheetLabel,'A4','Birch');
    await gridValue(sheetLabel,'B5','14');
    await gridValue(sheetLabel,'C6','0.00');
    for(const [address,{value,fallback}] of Object.entries(expected)) {
      const selector=cell(address)+marker+'[data-diagnostic="invalid-style-index"]';
      await until(()=>evaluate(`(() => {
        const item=${ui(selector)};
        return item?.getBoundingClientRect().height === 8 && item.title.includes(${JSON.stringify(value)})
          && item.getAttribute('aria-label').includes(${JSON.stringify('样式 '+fallback)});
      })()`),'render accessible cell-specific diagnostic at '+address);
    }
    assert.equal(await evaluate('Boolean('+ui(cell('C6')+marker)+')'),false);
    assert.equal(await evaluate('getComputedStyle('+ui(cell('A4'))+').backgroundColor'),'rgb(33, 71, 92)');
  };
  assert.equal(verify(source),777);
  await resize(1660,940);
  await openOffice(filename,grid);
  await render();
  await shot('xlsx-95-cell-style-diagnostics');
  await hit('edit the readable workbook alongside its style diagnostics','.document-mode[aria-label="编辑"]');
  const nameBox='.worksheet-formula-editing > .worksheet-name-box, .worksheet-formula-editing > input:first-child';
  await until(()=>evaluate('Boolean('+ui(nameBox)+')'),'worksheet name box remains editable');
  await pressEnter(nameBox,'E12');
  await until(()=>evaluate('Boolean('+ui(cell('E12')+'.worksheet-active-cell')+')'),'select unaffected value for native edit');
  await pressEnter('.worksheet-formula-editing > .worksheet-formula-input','808');
  await gridValue(sheetLabel,'E12','808');
  await saveDocument();
  const bytes=readFileSync(path);
  assert.equal(verify(bytes),808);
  const readParts=bytes=>unzipSync(bytes);
  const actual=readParts(bytes);
  assert.deepEqual(actual['xl/styles.xml'],readParts(source)['xl/styles.xml']);
  const xml=strFromU8(actual['xl/worksheets/sheet2.xml']);
  assert.match(xml,/<x:c r="A4" s="799"/u);
  assert.match(xml,/<x:c r="B5" s="invalid"/u);
  await reopenSavedOffice(filename,grid);
  await render();
  await gridValue(sheetLabel,'E12','808');
  await shot('xlsx-95-diagnostics-after-native-reopen');
  if(savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-95-adjacent-edit-reopened.xlsx'));
  passed('XLSX-V022');
}
