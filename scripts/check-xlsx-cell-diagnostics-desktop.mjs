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
  await pressEnter('.worksheet-formula-editing > input:last-child','808');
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
