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
  project,savedChecklistSamples,host,pressEnter,mouseClick,ui,passed,valueOf,waitForForm,call}) {
  const wait=(selector,caption)=>until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const show=(ref,value)=>until(()=>evaluate(ui(cell(ref))+'?.textContent.trim() === '+JSON.stringify(value)),ref+' displays '+value);
  const frame=()=>evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  const mode=async()=> {
    const readToggle = '.document-mode[aria-label="编辑"]:not([aria-busy=true])';
    await until(()=>evaluate('Boolean('+ui(name)+' || '+ui(readToggle)+')'),'the active workbook exposes its edit tools or its edit button');
    if (!await evaluate('Boolean('+ui(name)+')')) {
      await evaluate(ui(readToggle)+'?.click()');
    }
    await wait(name,'editing formula tools are ready');
  };
  const select=async ref=>{
    const revision = String((await status()).revision);
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision === '+JSON.stringify(revision)),
      'the native worksheet revision is displayed before changing the target');
    await pressEnter(name,ref);
    await wait(cell(ref.split(':')[0])+'.worksheet-active-cell','active native range '+ref);
    await frame();
  };
  const native=async()=> {
    const result=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:'workbook:sheet:1',
      rowStart:1,columnStart:1,rowCount:8,columnCount:6});
    return Object.fromEntries(result.content.rows.flatMap(row=>row.cells.map(cell=>[cell.ref,cell])));
  };
  const history = label=>hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  const home = () => hit('open the worksheet Home ribbon','.document-ribbon [role=tab][aria-label="开始"]');
  const formula = '.worksheet-formula-input';
  const write = async (ref,value)=>{ await select(ref); await pressEnter(formula,value) };
  const status = async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const rules = async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'}))
    .content.workbook.sheets[0].dataValidations;
  let lastMarker;
  async function copy(ref) {
    await select(ref);
    await home();
    await mouseClick(command('复制选区'));
    lastMarker=await until(async()=>{
      const value=await evaluate(`navigator.clipboard.read().then(async items=>{
        const item=items.find(item=>item.types.includes(${JSON.stringify(marker)}));
        return item ? (await item.getType(${JSON.stringify(marker)})).text():'';
      })`).catch(()=>'');
      return value && value!==lastMarker ? value:false;
    },'typed clipboard includes the copied worksheet range');
  }
  async function paste(ref,mode='全部') {
    await select(ref);
    await home();
    await mouseClick(command('选择性粘贴'));
    const choice = '[role=menuitem][aria-label='+JSON.stringify(mode)+']';
    await wait(choice,'native paste mode '+mode+' is available');
    await mouseClick(choice);
  }
  async function setList(ref,items) {
    await select(ref);
    await hit('open the Data tab for the validation rule','.document-ribbon [role=tab][aria-label="数据"]');
    await hit('open the native data-validation editor',command('有效性'));
    const dialog='.sheet-validation-dialog';
    await valueOf(dialog+' select[aria-label="允许"]','list');
    await wait(dialog+' [aria-label="来源"]','literal validation items are editable');
    await valueOf(dialog+' [aria-label="来源"]',items);
    await hit('apply the list to the selected cells',dialog+' button[type=submit]');
    await waitForForm();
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
  await history('撤销');
  await show('C5','51.2');
  assert.deepEqual((await native()).C5,before.C5);
  await history('重做');
  await show('C5','05/07/2011 12:00');
  assert.deepEqual((await native()).C5,updated.C5);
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

  await mode();
  await write('C2','=B2+$B$2');
  await until(async()=>(await native()).C2?.formulaBarValue==='=B2+$B$2','source formula uses both relative and absolute operands');
  await write('D2',"='Source calibrations'!$B$2");
  await until(async()=>(await native()).D2?.formulaBarValue==="='Source calibrations'!$B$2",'source formula retains its named worksheet qualification');
  await setList('E3:E4','Accepted,Hold');
  await until(async()=>(await rules())?.some(rule=>rule.ranges.includes('E3:E4')),'source workbook has the native list validation');
  await copy('C2');
  const sourceCopy=await activeDocument();
  const switchTo = async name=>{
    await hit('activate '+name,tab(name));
    await wait('.tab[data-active=true] button[aria-label='+JSON.stringify(name)+']',name+' activates its own workbook tab');
    await mode();
  };
  await switchTo(receiving);
  await write('C6','8');
  await show('C6','8');
  const originalFormulaArea=await native();
  await paste('D6','仅公式');
  await show('D6','67');
  let relative=(await native()).D6;
  assert.equal(relative.formulaBarValue,'=C6+$B$2');
  assert.equal(relative.textKind,'number');
  assert.equal(Number(relative.rawValue),67);
  await history('撤销');
  await until(async()=>JSON.stringify((await native()).D6)===JSON.stringify(originalFormulaArea.D6),'undo restores the unmodified formula destination');
  await history('重做');
  await show('D6','67');

  await switchTo(origin);
  assert.equal(await activeDocument(),sourceCopy);
  await copy('D2');
  await switchTo(receiving);
  await paste('D7','仅公式');
  await show('D7','#REF!');
  const qualified=(await native()).D7;
  assert.equal(qualified.formulaBarValue,"='Source calibrations'!$B$2");
  await history('撤销');
  await show('D7','');
  await history('重做');
  await show('D7','#REF!');

  await write('D8','Legacy');
  await show('D8','Legacy');
  await setList('D8:E8','Legacy,Deferred');
  const beforeRule=(await native()).D8;
  await switchTo(origin);
  await copy('E3');
  await switchTo(receiving);
  await paste('D8','仅数据验证');
  await until(async()=> {
    const values=await rules();
    return values?.some(rule=>rule.ranges.includes('D8') && rule.formula1==='"Accepted,Hold"')
      && values.some(rule=>rule.ranges.includes('E8') && rule.formula1==='"Legacy,Deferred"');
  },'only the selected target gets the source validation and the old neighboring rule is retained');
  assert.deepEqual((await native()).D8,beforeRule);
  await history('撤销');
  await until(async()=>(await rules()).some(rule=>rule.ranges.includes('D8:E8') && rule.formula1==='"Legacy,Deferred"'),
    'undo puts the destination list back across both cells');
  await history('重做');
  await until(async()=>(await rules()).some(rule=>rule.ranges.includes('D8') && rule.formula1==='"Accepted,Hold"'),
    'redo restores just the copied validation');
  const beforeFailure=await status();
  await select('D8');
  await call('Input.insertText',{text:'Rejected'});
  for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
  await wait('.sheet-validation-alert[data-severity="stop"]','the actual copied rule blocks an invalid entry');
  assert.equal((await status()).revision,beforeFailure.revision);
  await show('D8','Legacy');
  await hit('cancel the rejected entry','.sheet-validation-alert button[aria-label="取消"]');
  await saveDocument();
  await reopenSavedOffice(receiving,grid);
  await show('D6','67');
  await show('D7','#REF!');
  await show('D8','Legacy');
  relative=(await native()).D6;
  assert.equal(relative.formulaBarValue,'=C6+$B$2');
  assert.equal((await native()).D7.formulaBarValue,qualified.formulaBarValue);
  assert.ok((await rules()).some(rule=>rule.ranges.includes('D8') && rule.formula1==='"Accepted,Hold"'));
  assert.ok((await rules()).some(rule=>rule.ranges.includes('E8') && rule.formula1==='"Legacy,Deferred"'));
  await shot('xlsx-visual-111-formulas-and-rules-reopened');
  if (savedChecklistSamples) copyFileSync(join(project,receiving),join(savedChecklistSamples,'xlsx-visual-111-cross-book-reopened.xlsx'));
  console.log('XLSX-111: foreign calendar and formats, relative, absolute and unavailable sheet references, copied validation and history verified.');
}
