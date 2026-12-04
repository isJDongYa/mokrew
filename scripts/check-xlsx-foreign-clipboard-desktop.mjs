import assert from 'node:assert/strict';
import {copyFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';

const origin='xlsx-65-foreign-workbook-origin-1904.xlsx';
const receiving='xlsx-65-foreign-workbook-destination.xlsx';
export const xlsxForeignClipboardFixtures=[origin,receiving];
const grid='.worksheet-grid:not([hidden])';
const name='.worksheet-formula-editing > input:first-child';
const cell=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
const command=label=>'.document-ribbon button[aria-label='+JSON.stringify(label)+']';
const tab=name=>'.tab button.title[aria-label='+JSON.stringify(name)+']';
const marker='web application/x-mokrew-sheet-selection';

export async function checkXlsxForeignClipboard({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,hit,toggleMax,resize,
  project,savedChecklistSamples,host,pressEnter,mouseClick,ui,passed}) {
  const wait=(selector,caption)=>until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const show=(ref,value)=>until(()=>evaluate(ui(cell(ref))+'?.textContent.trim() === '+JSON.stringify(value)),ref+' displays '+value);
  const frame=()=>evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  const mode=async()=> {
    await hit('enter native worksheet editing','.document-mode[aria-label="编辑"]');
    await wait(name,'editing formula tools are ready');
  };
  const select=async ref=>{
    await pressEnter(name,ref);
    await wait(cell(ref.split(':').at(-1))+'.worksheet-active-cell','active native range '+ref);
    await frame();
  };
  const native=async()=> {
    const result=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:'workbook:sheet:1',
      rowStart:1,columnStart:1,rowCount:8,columnCount:6});
    return Object.fromEntries(result.content.rows.flatMap(row=>row.cells.map(cell=>[cell.ref,cell])));
  };
  let lastMarker;
  async function copy(ref) {
    await select(ref);
    await mouseClick(command('复制选区'));
    lastMarker=await until(async()=>{
      const value=await evaluate(`navigator.clipboard.read().then(async items=>{
        const item=items.find(item=>item.types.includes(${JSON.stringify(marker)}));
        return item ? (await item.getType(${JSON.stringify(marker)})).text():'';
      })`).catch(()=>'');
      return value && value!==lastMarker ? value:false;
    },'typed clipboard includes the copied worksheet range');
  }
  async function paste(ref) {
    await select(ref);
    await mouseClick(command('选择性粘贴'));
    await mouseClick('[role=menuitem][aria-label="全部"]');
  }
  async function editDateSystem(expected) {
    const model=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'});
    assert.equal(model.content.workbook.dateSystem,expected);
  }

  await resize(1720,1000);
  await openOffice(origin,grid);
  await editDateSystem('1904');
  await show('A2','05/07/2011 12:00');
  await mode();
  const source=(await native()).A2;
  assert.equal(Number(source.rawValue),39267.5);
  const sourceId=await activeDocument();
  await copy('A2:B2');
  await toggleMax(false);
  await openOffice(receiving,grid);
  await editDateSystem('1900');
  await show('C5','51.2');
  await mode();
  const before=await native();
  assert.equal(before.C5.style.backgroundColor.toLowerCase(),'#f9d69b');
  await paste('C5');
  await show('C5','05/07/2011 12:00');
  await show('D5','720.5 kPa');
  const updated=await native();
  assert.equal(Number(updated.C5.rawValue),40729.5);
  assert.equal(updated.C5.style.backgroundColor.toLowerCase(),'#ddeffc');
  assert.equal(updated.C5.style.color.toLowerCase(),'#2c4267');
  assert.equal(updated.C5.style.fontWeight,700);
  assert.equal(updated.C5.style.fontStyle,'normal');
  assert.equal(updated.C5.style.fontSize,14);
  assert.equal(updated.D5.style.numberFormat,'0.0 "kPa"');
  assert.equal(updated.B4.styleId,before.B4.styleId);
  assert.notEqual(updated.C5.styleId,before.C5.styleId);
  assert.notEqual(updated.C5.styleId,source.styleId);
  await shot('xlsx-65-copied-foreign-styles-and-date');
  await saveDocument();
  const format=Buffer.from(unzipSync(readFileSync(join(project,receiving)))['xl/styles.xml']).toString();
  assert.match(format,/DDEFFC/u);
  await reopenSavedOffice(receiving,grid);
  await show('C5','05/07/2011 12:00');
  await show('D5','720.5 kPa');
  assert.equal((await native()).C5.style.backgroundColor.toLowerCase(),'#ddeffc');
  if(savedChecklistSamples) copyFileSync(join(project,receiving),join(savedChecklistSamples,'xlsx65-cross-workbook-destination-reopened.xlsx'));
  passed('XLSX-E067');

  await mode();
  await copy('C5');
  await hit('return to the original 1904 workbook',tab(origin));
  await wait(name,'the original editable workbook has its own retained dock tab');
  assert.equal(await activeDocument(),sourceId);
  await paste('C5');
  await show('C5','05/07/2011 12:00');
  assert.equal(Number((await native()).C5.rawValue),39267.5);
  await saveDocument();
  await reopenSavedOffice(origin,grid);
  await show('C5','05/07/2011 12:00');
  await editDateSystem('1904');
  assert.equal(Number((await native()).C5.rawValue),39267.5);
  if(savedChecklistSamples) copyFileSync(join(project,origin),join(savedChecklistSamples,'xlsx65-cross-workbook-origin-reopened.xlsx'));
  await shot('xlsx-65-reopened-native-1904-transfer');
  passed('XLSX-E068','XLSX-V012');
}
