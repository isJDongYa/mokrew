import assert from 'node:assert/strict';
import { copyFileSync,mkdirSync,readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const name='xlsx-129-native-blocked-spill.xlsx';
export const xlsxSpillInteropFixtures=[name];
const sheet='Spill Lab';
const grid='.worksheet-grid';
const field=`${grid} td[data-cell="E11"]`;
const nameBox='.worksheet-formula > input:first-child';
const formula='.worksheet-formula > input:last-child';

export async function checkXlsxSpillInterop(context){
  const {openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,toggleMax,project,savedChecklistSamples,
    ui,pressEnter,gridValue,resize}=context;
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
  await resize(1540,920);
  await openOffice(name,grid);
  await cells({D10:'1',E10:'50',E11:'Occupied cell',G10:'50',H10:'2',I10:'7',I11:'#SPILL!'});
  await hit('show workbook editing tools','.document-mode[aria-label="编辑"]');
  await until(()=>evaluate('Boolean('+ui(formula+':not([readonly]):not(:disabled)')+')'),'enable the native formula bar');
  await select('D10');
  await pressEnter(formula,'3');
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
  await shot('checklist-xlsx-129-spill-reopened-and-blocker');
  await toggleMax(false);
  if(savedChecklistSamples){
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,'xlsx-129-native-interoperable-spill-reopened.xlsx'));
  }
  console.log(witness ? 'XLSX-V016 mokrew desktop matched the Excel-verified workbook and reopened both spill errors.'
    : 'XLSX-V016 mokrew desktop reopened both spill errors after native save.');
}
