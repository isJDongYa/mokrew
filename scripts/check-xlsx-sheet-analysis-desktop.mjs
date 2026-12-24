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

const fixture='xlsx-92-sheet-background-and-split.xlsx';
const image='xlsx-92-sheet-background-tile.png';
export const xlsxSheetAnalysisFixtures=[fixture,image];
const grid='.worksheet-grid:not([hidden])';
const names='.worksheet-formula-editing > input:first-child';
const cell=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
const tab=name=>'.worksheet-tab[aria-label='+JSON.stringify(name)+']';
const ribbon=caption=>'.document-ribbon button[aria-label='+JSON.stringify(caption)+']';
const page=caption=>'.document-ribbon [role=tab][aria-label='+JSON.stringify(caption)+']';
const split='.sheet-workbook-split';
const analysis='.sheet-analysis-tool.sheet-consolidate';
const field=(panel,caption)=>panel+' :is(input,select)[aria-label='+JSON.stringify(caption)+']';
const action=(panel,caption)=>panel+' button[aria-label='+JSON.stringify(caption)+']';

export async function checkXlsxSheetAnalysis({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,hit,resize,
  project,savedChecklistSamples,host,pressEnter,mouseClick,ui,passed}) {
  const wait=(selector,caption)=>until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const present=(ref,value)=>until(()=>evaluate(ui(cell(ref))+'?.textContent.trim() === '+JSON.stringify(value)),ref+' renders '+value);
  const model=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.workbook;
  async function editMode() {
    await hit('enter the native worksheet editor','.document-mode[aria-label="编辑"]');
    await wait(names,'the spreadsheet edit controls have mounted');
  }
  async function showSheet(name) {
    await hit('open worksheet '+name,tab(name));
    await wait(tab(name)+'[aria-selected="true"]','select worksheet '+name);
  }
  async function select(ref) {
    await until(()=>evaluate(`new Promise(resolve=>{
      const selector=${JSON.stringify(names)};
      const entry=document.querySelector(selector);
      requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(entry?.isConnected
        && entry===document.querySelector(selector) && entry.getBoundingClientRect().width>0)));
    })`),'the editable name box is attached and laid out');
    await pressEnter(names,ref);
    await wait(cell(ref.split(':')[0])+'.worksheet-active-cell','selected worksheet range '+ref);
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  }
  const fieldValue=(panel,name,value)=>evaluate(`(() => {
    const option=${ui(field(panel,name))};
    option.value=${JSON.stringify(value)};
    option.dispatchEvent(new Event('input',{bubbles:true}));
    option.dispatchEvent(new Event('change',{bubbles:true}));
  })()`);
  const tiled=()=>until(()=>evaluate(`(() => {
    const node=${ui(grid+' .worksheet-surface')};
    return !!node && getComputedStyle(node).backgroundImage.startsWith('url("data:image/png;base64,');
  })()`),'native worksheet background is decoded and visible');
  const panelPainted=(panel,caption)=>until(()=>evaluate(`new Promise(resolve=>{
    const panel=${ui(panel)};
    requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(!!panel?.isConnected
      && Number(getComputedStyle(panel).opacity)===1
      && panel.getAnimations().every(animation=>animation.playState==='finished'))));
  })`),caption+' is fully painted');
  async function layout() { await hit('open the page layout ribbon',page('页面')) }
  async function enterData() { await hit('open the data ribbon',page('数据')) }

  await resize(1740,1000);
  await openOffice(fixture,grid);
  await present('B2','Cedar');
  await editMode();
  await layout();
  await hit('choose a local worksheet background image',ribbon('背景图片'));
  const picker='.path-picker[open]';
  const address=picker+' .path-picker-toolbar input';
  await wait(address,'image picker is mounted');
  await evaluate(`(() => { const address=${ui(address)}; address.value=${JSON.stringify(project)}; address.form.requestSubmit() })()`);
  await hit('select the native worksheet background tile',picker+' .path-picker-row[data-path='+JSON.stringify(join(project,image))+']');
  await hit('accept the local image',picker+' .path-picker-accept');
  await tiled();
  await present('B2','Cedar');
  await shot('xlsx-92-native-grid-background');
  await showSheet('Totals');
  await present('A1','Inspection area totals');
  assert.equal(await evaluate('Boolean('+ui(grid+'[data-sheet-background]')+')'),false);
  await showSheet('Work log');
  await present('B2','Cedar');
  await tiled();
  await select('A1:C5');
  await enterData();
  await hit('open worksheet split preview',ribbon('分拆工作表'));
  await wait(field(split,'源范围'),'split worksheet form is visible');
  // Exercise a fast prefix edit in the same task as re-reading the headings.
  await evaluate(`(()=>{
    const source=${ui(field(split,'源范围'))};
    source.dispatchEvent(new Event('change',{bubbles:true}));
    const prefix=${ui(field(split,'结果工作表名前缀'))};
    prefix.value='Run';
    prefix.dispatchEvent(new Event('input',{bubbles:true}));
  })()`);
  // Updating the prefix must neither abort header discovery nor discard the edit.
  assert.equal(await evaluate(ui(field(split,'结果工作表名前缀'))+'.value'),'Run');
  const key=field(split,'拆分的依据');
  await wait(key+' option[value="3"]','the three key columns are ready');
  assert.deepEqual(await evaluate('Array.from('+ui(key)+'.options,o=>o.text)'),['Zone (A)','Valve (B)','Volume (C)']);
  assert.equal(await evaluate(ui(key)+'.value'),'1');
  assert.equal(await evaluate(ui(field(split,'源范围'))+'.value'),'A1:C5');
  await mouseClick(action(split,'预览分拆'));
  await wait(split+' [data-split-sheet="Run North"]','first split output is previewed');
  await wait(split+' [data-split-sheet="Run East (2)"]','colliding output name is resolved in the preview');
  assert.equal((await model()).sheets.length,3);
  await panelPainted(split,'split results');
  await shot('xlsx-92-split-results-preview');
  await mouseClick(action(split,'创建工作表'));
  await wait(tab('Run East (2)'),'split creates native worksheets');
  await showSheet('Run North');
  await present('B1','Valve');
  await present('B2','Cedar');
  await present('B3','Pine');
  await present('C3','8.0 L');
  await showSheet('Run East (2)');
  await present('B2','Oak');
  await present('B3','Elm');
  const north=(await model()).sheets.find(sheet=>sheet.name==='Run North').id;
  const east=(await model()).sheets.find(sheet=>sheet.name==='Run East (2)').id;
  await showSheet('Totals');
  await select('B3');
  await enterData();
  await hit('open worksheet consolidation',ribbon('合并计算'));
  const ref=field(analysis,'引用位置'),sources=field(analysis,'所有引用位置');
  await wait(ref,'the consolidation reference input is visible');
  assert.notEqual(north,east);
  assert.equal(await evaluate(ui(field(analysis,'函数'))+'.value'),'SUM');
  const locations=[`'Run North'!$C$2:$C$3`,`'Run East (2)'!$C$2:$C$3`];
  for(const [i,address] of locations.entries()){
    await fieldValue(analysis,'引用位置',address);
    await mouseClick(action(analysis,'添加(A)')+':not(:disabled)');
    await wait(sources+' option:nth-child('+(i+1)+')','source '+address+' was added');
    assert.deepEqual(await evaluate('Array.from('+ui(sources)+'.options,o=>o.value)'),locations.slice(0,i+1));
  }
  await mouseClick(analysis+' summary');
  assert.equal(await evaluate(ui(field(analysis,'目标首格'))+'.value'),'B3');
  const linked=field(analysis,'创建到源数据的链接');
  assert.equal(await evaluate(ui(linked)+'.checked'),false);
  await mouseClick(linked);
  await mouseClick(action(analysis,'刷新预览'));
  for(const [cell,value,row] of [['B3','10','2'],['B4','13','3']]){
    const projected=ui(analysis+' [data-analysis-cell='+cell+']');
    const formula=`=SUM('Run North'!C${row},'Run East (2)'!C${row})`;
    await until(()=>evaluate(projected+'?.title === '+JSON.stringify(formula)),'consolidation preview links '+cell+' to both sources');
    assert.equal(await evaluate(projected+'.textContent'),value);
  }
  await panelPainted(analysis,'consolidation preview');
  await shot('xlsx-92-multi-sheet-consolidation-preview');
  await hit('write consolidation output',analysis+' button[type=submit]:not(:disabled)');
  await present('B3','10');
  await present('B4','13');
  await saveDocument();

  const saved=join(project,fixture);
  const full=unzipSync(readFileSync(saved));
  assert.ok(full['xl/media/worksheet-background-1.png']);
  assert.match(Buffer.from(full['xl/worksheets/sheet1.xml']).toString(),/picture[^>]*r:id="rIdSheetBackground1"/u);
  if(savedChecklistSamples) copyFileSync(saved,join(savedChecklistSamples,'xlsx92-background-split-consolidation-reopened.xlsx'));
  await reopenSavedOffice(fixture,grid);
  await showSheet('Totals');
  await present('B3','10');
  await present('B4','13');
  const projection=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:'workbook:sheet:2',
    rowStart:3,columnStart:2,rowCount:2,columnCount:1})).content;
  assert.equal(projection.rows[0].cells[0].formula,"SUM('Run North'!C2,'Run East (2)'!C2)");
  await showSheet('Run North');
  await present('C3','8.0 L');
  await showSheet('Work log');
  await present('B2','Cedar');
  await tiled();
  await editMode();
  await layout();
  await hit('remove the native worksheet background',ribbon('移除工作表背景图'));
  await until(()=>evaluate('!'+ui(grid+'[data-sheet-background]')),'grid background is removed');
  await saveDocument();
  const bare=unzipSync(readFileSync(saved));
  assert.ok(!bare['xl/media/worksheet-background-1.png']);
  await reopenSavedOffice(fixture,grid);
  await showSheet('Work log');
  await present('B2','Cedar');
  assert.equal(await evaluate('Boolean('+ui(grid+'[data-sheet-background]')+')'),false);
  if(savedChecklistSamples) copyFileSync(saved,join(savedChecklistSamples,'xlsx92-background-removed-reopened.xlsx'));
  passed('XLSX-E145','XLSX-E146','XLSX-E147');
}
