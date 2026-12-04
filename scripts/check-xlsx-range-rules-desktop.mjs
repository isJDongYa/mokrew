import assert from 'node:assert/strict';
import {copyFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';

const fixture='xlsx-93-native-range-rules.xlsx';
export const xlsxRangeRuleFixtures=[fixture];
const grid='.worksheet-grid:not([hidden])';
const nameBox='.worksheet-formula-editing > input:first-child';
const cutButton='.document-ribbon button[aria-label="剪切选区"]';
const tab=name=>'.worksheet-tab[aria-label='+JSON.stringify(name)+']';
const cell=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
const bars=ref=>cell(ref)+' .worksheet-conditional-bar';
const pick=grid+' .sheet-validation-picker:not([hidden])';
const option=value=>'[role=menuitem][aria-label='+JSON.stringify(value)+']';
const clipboardType='web application/x-mokrew-sheet-selection';
const input='workbook:sheet:1';
const reserve='workbook:sheet:2';
const report='workbook:sheet:3';

export async function checkXlsxRangeRules({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,hit,resize,
  project,savedChecklistSamples,host,call,pressEnter,mouseClick,ui,passed}) {
  const wait=(selector,caption)=>until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const visible=(ref,value)=>until(()=>evaluate(ui(cell(ref))+'?.textContent.trim() === '+JSON.stringify(value)),ref+' renders '+value);
  const percentage=ref=>evaluate('Number('+ui(bars(ref))+'?.dataset.percentage)');
  async function select(ref) {
    await until(()=>evaluate(`new Promise(resolve=>{
      const selector=${JSON.stringify(nameBox)};
      const entry=document.querySelector(selector);
      requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(entry?.isConnected
          && entry===document.querySelector(selector) && entry.getBoundingClientRect().width>0)));
    })`),'worksheet name box is mounted and stable');
    await pressEnter(nameBox,ref);
    await wait(cell(ref.split(':').at(-1))+'.worksheet-active-cell','worksheet selected '+ref);
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  }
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
    })`),caption+' can receive pointer input');
    await mouseClick(selector);
  }
  async function shortcut(key) {
    const modifiers=process.platform==='darwin'?4:2;
    await call('Input.dispatchKeyEvent',{type:'rawKeyDown',key,code:'Key'+key.toUpperCase(),modifiers,
      windowsVirtualKeyCode:key.toUpperCase().charCodeAt(0)});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key,code:'Key'+key.toUpperCase(),modifiers});
  }
  let lastMarker;
  async function cut(ref) {
    await select(ref);
    await clickReady(cutButton,'cut selected worksheet cells');
    lastMarker=await until(async()=>{
      const value=await evaluate(`navigator.clipboard.read().then(async items=>{
        const item=items.find(item=>item.types.includes(${JSON.stringify(clipboardType)}));
        return item ? (await item.getType(${JSON.stringify(clipboardType)})).text():'';
      })`).catch(()=>'');
      return value && value!==lastMarker ? value:false;
    },'cut placed a native pending move on the clipboard');
  }
  async function paste(ref) {
    await select(ref);
    await clickReady(cell(ref),'the destination cell '+ref);
    await shortcut('v');
  }
  const workbook=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.workbook;
  const info=async id=>(await workbook()).sheets.find(sheet=>sheet.id===id);
  const reportFormulas=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:report,
    rowStart:2,columnStart:1,rowCount:1,columnCount:2})).content.rows[0].cells.map(item=>item.formula);
  async function edit() {
    await hit('enter worksheet edit mode','.document-mode[aria-label="编辑"]');
    await wait(nameBox,'worksheet formula editing controls are mounted');
  }
  async function showSheet(name) {
    await clickReady(tab(name),name+' tab');
    await wait(tab(name)+'[aria-selected=true]',name+' selected');
  }
  async function openList(ref,first,second) {
    await select(ref);
    await clickReady(pick,'show validation choices for '+ref);
    await wait(option(first),first+' is presented by the transferred rule');
    await clickReady(option(second),second+' is selectable');
  }

  await resize(1740,1000);
  await openOffice(fixture,grid);
  await visible('A2','10');
  await until(()=>percentage('A5').then(value=>value===100),'original grouped data bar reaches 100%');
  await edit();
  await cut('A3:C4');
  await paste('G4');
  await visible('G4','30');
  await visible('G5','50');
  await until(async()=>await percentage('G4')<await percentage('G5'),'partial cut retained one variable-width data bar group');
  assert.deepEqual((await info(input)).conditionalFormattingRules[0].ranges,['A2','A5','G4:G5']);
  assert.ok((await info(input)).dataValidations.some(item=>item.ranges.join(' ')==='H4:H5'));
  await shot('xlsx-93-partial-cut-grouped-data-bars');
  await hit('undo the partial move','.office-quick-actions button[aria-label="撤销"]');
  await visible('A3','30');
  await cut('A2:C5');
  await showSheet('Reserve line');
  await visible('E8','Before');
  await paste('D8');
  await visible('F11','180');
  await until(async()=>await percentage('D8')<await percentage('D10') && await percentage('D10')<await percentage('D11'),
    'destination draws different data-bar widths from the native range');
  assert.deepEqual(await reportFormulas(),["'Reserve line'!$D$9","SUM('Reserve line'!D8:D11)"]);
  assert.deepEqual((await info(reserve)).dataValidations.map(item=>[item.source,item.ranges]),
    [['base',['E12']],['base',['E8:E11']],['x14',['F8:F11']]]);
  await select('E8');
  await clickReady(pick,'open the moved list');
  await wait(option('Ready'),'Ready choice renders');
  await until(()=>evaluate(`(() => { const menu=${ui(option('Hold'))}?.closest('.menu'); return !!menu && Number(getComputedStyle(menu).opacity)===1 })()`),
    'validation choices have painted');
  await shot('xlsx-93-moved-validation-choices-and-bars');
  await clickReady(option('Hold'),'select the moved Hold choice');
  await visible('E8','Hold');
  await openList('E12','Before','After');
  await visible('E12','After');
  await saveDocument();
  const saved=join(project,fixture);
  const packageXml=unzipSync(readFileSync(saved));
  const reserveXml=Buffer.from(packageXml['xl/worksheets/sheet2.xml']).toString();
  assert.match(reserveXml,/sqref="D8:D11"/u);
  assert.match(reserveXml,/<xm:sqref>F8:F11<\/xm:sqref>/u);
  assert.doesNotMatch(Buffer.from(packageXml['xl/worksheets/sheet1.xml']).toString(),/conditionalFormatting|dataValidation/u);
  await reopenSavedOffice(fixture,grid);
  await showSheet('Reserve line');
  await visible('E8','Hold');
  await visible('E12','After');
  await until(async()=>await percentage('D8')<await percentage('D11'),'reopened native file renders the grouped data bars');
  await shot('xlsx-93-native-cut-rules-reopened');
  if(savedChecklistSamples) copyFileSync(saved,join(savedChecklistSamples,'xlsx93-native-cut-rules-reopened.xlsx'));
  passed('XLSX-E136','XLSX-E137');
}
