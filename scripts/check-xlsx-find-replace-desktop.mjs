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

const fixture='xlsx-72-native-scoped-find-replace.xlsx';
export const xlsxFindReplaceFixtures=[fixture];
const secondFixture='xlsx-06-frozen-panes-merged-grid.xlsx';
export const xlsxValidatedReplaceFixtures=[fixture,secondFixture];
const grid='.worksheet-grid:not([hidden])';
const names='.worksheet-formula-editing > input:first-child';
const pane='.sheet-find-dialog[open]';
const source='workbook:sheet:1';
const other='workbook:sheet:2';
const field=title=>pane+' :is(input,select)[aria-label='+JSON.stringify(title)+']';
const action=title=>pane+' button[aria-label='+JSON.stringify(title)+']';
const entry=(ref,sheet=source)=>pane+' [data-sheet-find-cell='+JSON.stringify(ref)+'][data-sheet-find-sheet='+JSON.stringify(sheet)+']';
const cell=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';

export async function checkXlsxValidatedReplace({activeDocument,call,evaluate,gridValue,hit,host,mouseClick,openOffice,
  pressEnter,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,toggleMax,ui,until,valueOf,waitForForm}) {
  const wait=(selector,description)=>until(()=>evaluate('Boolean('+ui(selector)+')'),description);
  const audit=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const key=async(key,code,number,modifiers=0)=>{
    for (const type of ['rawKeyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code,windowsVirtualKeyCode:number,modifiers});
  };
  const set=(title,value)=>evaluate(`(() => {
    const input=${ui(field(title))};
    input.value=${JSON.stringify(value)};
    input.dispatchEvent(new Event('input',{bubbles:true}));
  })()`);
  const show=()=>gridValue('Valve register','B2','3');
  const native=async()=>{
    const {content}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:source,
      rowStart:2,rowCount:2,columnStart:1,columnCount:4});
    return Object.fromEntries(content.rows.flatMap(row=>row.cells.map(cell=>[cell.ref,cell])));
  };
  await resize(1630,940);
  await openOffice(fixture,grid);
  await show();
  await hit('open native workbook editing','.document-mode[aria-label="编辑"]');
  await wait(names,'the editable name box is ready');
  await pressEnter(names,'B2');
  await wait(cell('B2')+'.worksheet-active-cell','select the native validation target');
  await hit('open the Data tab','.document-ribbon [data-office-tab=data]');
  await hit('open Data validation','.document-ribbon button[aria-label="有效性"]');
  const rule='.sheet-validation-dialog';
  const condition=label=>rule+' :is(input,select,textarea)[aria-label='+JSON.stringify(label)+']';
  await valueOf(condition('允许'),'whole');
  await valueOf(condition('最小值'),'1');
  await valueOf(condition('最大值'),'9');
  await hit('edit the error warning',rule+' [role=tab][aria-label="出错警告"]');
  await valueOf(rule+' .sheet-validation-tab:not([hidden]) [aria-label="标题"]','Reading must remain in range');
  await hit('apply the Stop validation rule',rule+' button[type=submit]');
  await waitForForm();
  await pressEnter(names,'B2');
  await until(()=>evaluate('document.activeElement === '+ui(grid+' .worksheet-cell-input')),'the worksheet owns the search shortcut');
  const nativeBefore=await native(),before=await audit(),owner=await activeDocument();
  await key('h','KeyH',72,2);
  await wait(pane,'open scoped replacement in the protected-by-rule workbook');
  await set('范围','selection');
  await set('查找内容','3');
  await set('替换为','99');
  await mouseClick(field('匹配整个单元格'));
  await mouseClick(action('预览替换'));
  await wait(entry('B2')+' .sheet-find-issue','invalid replacement reports the Stop rule before writing');
  assert.ok(await evaluate(ui(entry('B2')+' .sheet-find-issue')+'?.textContent.includes("Reading must remain in range")'));
  assert.equal(await evaluate(ui(action('全部替换'))+'?.disabled'),true);
  await mouseClick(entry('B2'));
  assert.equal(await evaluate(ui(action('替换所选'))+'?.disabled'),true);
  assert.equal((await audit()).revision,before.revision);
  await show();
  await shot('xlsx-visual-114-replacement-stopped-by-validation');
  await toggleMax(false);
  await openOffice(secondFixture,grid);
  assert.notEqual(await activeDocument(),owner);
  assert.equal(await evaluate('Boolean('+ui(pane)+')'),false);
  await toggleMax(false);
  await openOffice(fixture,grid);
  assert.equal(await activeDocument(),owner);
  await wait(entry('B2')+'[aria-selected=true] .sheet-find-issue','returning restores the owning workbook’s valid search and blocked preview');
  assert.equal(await evaluate(ui(field('查找内容'))+'?.value'),'3');
  await set('替换为','8');
  await mouseClick(action('预览替换'));
  await wait(entry('B2')+' .sheet-find-after','a valid retry keeps the same source and target');
  await mouseClick(action('全部替换'));
  await gridValue('Valve register','B2','8');
  await gridValue('Valve register','C2','10');
  if (await evaluate('Boolean('+ui(action('关闭'))+')')) await mouseClick(action('关闭'));
  const history=label=>hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  const historyBefore=await audit();
  await history('撤销');
  await until(async()=> (await audit()).revision!==historyBefore.revision,'the undo is executed')
    .catch(async e=>{throw new Error(e.message+' '+JSON.stringify([historyBefore,await audit(),(await native()).B2.value,await evaluate(ui('#notice')+'?.textContent')]))});
  await show().catch(async e=>{throw new Error(e.message+' '+JSON.stringify([historyBefore,await audit(),(await native()).B2.value,await evaluate(ui('#notice')+'?.textContent')]))});
  await gridValue('Valve register','C2','5');
  await history('重做');
  await gridValue('Valve register','B2','8');
  await gridValue('Valve register','C2','10');
  await saveDocument();
  await reopenSavedOffice(fixture,grid);
  await gridValue('Valve register','B2','8');
  const after=await native();
  assert.deepEqual([after.B2.textKind,after.B2.style,after.C2.formula,after.C2.rawValue],
    ['number',nativeBefore.B2.style,nativeBefore.C2.formula,'10']);
  assert.deepEqual(after.B3,nativeBefore.B3);
  const path=join(project,fixture);
  assert.match(Buffer.from(unzipSync(readFileSync(path))['xl/worksheets/sheet1.xml']).toString(),/<(?:\w+:)?dataValidation\b[^>]*sqref="B2"/u);
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-visual-114-validated-replacement-reopened.xlsx'));
  console.log('XLSX-114: a Stop rule protects replacement preview, workbook ownership is isolated, and a valid retry keeps native type and calculation through history and reopening.');
}

export async function checkXlsxFindReplace({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,hit,resize,
  project,savedChecklistSamples,host,call,pressEnter,mouseClick,ui,passed}) {
  const wait=(selector,caption)=>until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const present=(ref,value)=>until(()=>evaluate(ui(cell(ref))+'?.textContent.trim() === '+JSON.stringify(value)),ref+' renders '+value);
  const set=(title,value)=>evaluate(`(() => {
    const field=${ui(field(title))};
    field.value=${JSON.stringify(value)};
    field.dispatchEvent(new Event('input',{bubbles:true}));
  })()`);
  const click=title=>mouseClick(action(title));
  const results=(count,replaceable)=>until(()=>evaluate(`(() => {
    const status=${ui(pane+' .sheet-find-status')};
    return status?.dataset.sheetFindCount===${JSON.stringify(String(count))}
      ${replaceable!==undefined?'&& status.dataset.sheetReplaceableCount==='+JSON.stringify(String(replaceable)):''};
  })()`),count+' native find results'+(replaceable===undefined?'':' and '+replaceable+' safe replacements'));
  const clickFlag=title=>mouseClick(field(title));
  const native=async sheet=>{
    const value=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet,
      rowStart:1,columnStart:1,rowCount:8,columnCount:4});
    return Object.fromEntries(value.content.rows.flatMap(row=>row.cells.map(cell=>[cell.ref,cell])));
  };
  async function select(ref) {
    await until(()=>evaluate(`new Promise(resolve=>{
      const selector=${JSON.stringify(names)};
      const entry=document.querySelector(selector);
      requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(entry?.isConnected
        && entry===document.querySelector(selector) && entry.getBoundingClientRect().width>0)));
    })`),'the editable name box is attached and laid out');
    await pressEnter(names,ref);
    await wait(cell(ref.split(':')[0])+'.worksheet-active-cell','selected worksheet range '+ref);
  }
  async function open(replace) {
    const key=replace?'h':'f';
    const modifiers=process.platform==='darwin'&&!replace?4:2;
    await call('Input.dispatchKeyEvent',{type:'rawKeyDown',key,code:'Key'+key.toUpperCase(),modifiers,
      windowsVirtualKeyCode:key.toUpperCase().charCodeAt(0)});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key,code:'Key'+key.toUpperCase(),modifiers});
    await wait(pane,replace?'worksheet replacement dialog':'worksheet find dialog');
  }

  await resize(1720,1000);
  await openOffice(fixture,grid);
  await present('A2','Valve Cedar');
  await hit('enter worksheet edit mode','.document-mode[aria-label="编辑"]');
  await wait(names,'worksheet formula tools are ready');
  await present('A2','Valve Cedar');
  await select('A2');
  assert.equal(await evaluate('Boolean(' + ui(cell('A860')) + ')'), false);
  await open(false);
  await click('选项');
  await set('查找内容','Valve Cedar');
  await set('范围','workbook');
  await clickFlag('区分大小写');
  await clickFlag('匹配整个单元格');
  await click('查找全部');
  await results(4);
  await wait(entry('A860',other),'offscreen second-sheet value found from the editor');
  assert.equal(await evaluate('Boolean(' + ui(cell('A860')) + ')'), false);
  await mouseClick(entry('A860',other));
  await present('A860','Valve Cedar');
  await wait(cell('A860') + '.worksheet-active-cell','search selects the native offscreen address');
  assert.equal(await evaluate(ui(names) + '.value'), 'A860');
  await shot('xlsx-72-find-offscreen-cross-sheet');
  await click('关闭');
  await mouseClick('.worksheet-tab[aria-label="Valve register"]');
  await wait(cell('A2'),'return to first worksheet');

  await present('A2','Valve Cedar');
  await select('A2');
  await open(false);
  await click('选项');
  await set('查找对象','formula');
  await set('查找内容','SUM(B3,2)');
  await click('查找全部');
  await results(1);
  await wait(entry('C3'),'match formula syntax instead of numeric result');
  assert.equal(await evaluate(ui(entry('C3') + ' .sheet-find-before') + '.textContent'), '=SUM(B3,2)');
  await shot('xlsx-72-find-formula-source');
  await set('查找对象','value');
  await set('查找内容','');
  await clickFlag('匹配示例格式');
  await wait(field('示例单元格'),'cell format criterion is exposed');
  await click('查找全部');
  await results(2);
  await wait(entry('A2'),'sample style matched in A2');
  await wait(entry('A3'),'same native style matched in A3');
  assert.equal(await evaluate('Boolean('+ui(entry('A4'))+')'),false);
  await shot('xlsx-72-find-matching-native-format');
  await click('关闭');

  await select('A2');
  const beforeStyle=(await native(source)).A2;
  await open(true);
  await set('查找内容','');
  await set('替换为','');
  await clickFlag('匹配示例格式');
  await set('替换格式','italic');
  await click('预览替换');
  await results(2,2);
  await wait(entry('A2')+' [data-replacement-format=italic]','style-only preview uses the requested font');
  assert.deepEqual((await native(source)).A2.style,beforeStyle.style);
  await shot('L033-style');
  await mouseClick(entry('A2'));
  await click('替换所选');
  await until(async()=>(await native(source)).A2.style.fontStyle==='italic','the sample search changes only A2 formatting');
  await click('关闭');
  const afterStyle=(await native(source)).A2;
  assert.equal(afterStyle.value,beforeStyle.value);
  assert.equal(afterStyle.style.numberFormat,beforeStyle.style.numberFormat);
  await hit('undo style only','.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await until(async()=>JSON.stringify((await native(source)).A2.style)===JSON.stringify(beforeStyle.style),'undo restores original style');
  passed('XLSX-L-033');
  await select('A2:A3');
  await open(true);
  await set('范围','selection');
  await set('查找内容','Valve Cedar');
  await set('替换为','Yard Cedar');
  await clickFlag('匹配整个单元格');
  await click('预览替换');
  await results(1,1);
  await present('A2','Valve Cedar');
  assert.equal(await evaluate(ui(entry('A2')+' .sheet-find-after')+'?.textContent'),'Yard Cedar');
  assert.equal(await evaluate('Boolean('+ui(entry('A4'))+')'),false);
  await mouseClick(entry('A2'));
  await click('替换所选');
  await present('A2','Yard Cedar');
  await present('A4','Valve Cedar');
  await click('关闭');

  await select('C2:C3');
  await open(true);
  await set('范围','selection');
  await set('查找对象','formula');
  await set('查找内容','SUM(');
  await set('替换为','SUM))');
  await click('预览替换');
  await results(2,0);
  assert.equal(await evaluate(ui(entry('C2')+' .sheet-find-issue')+'?.textContent'),'公式语法无效');
  assert.equal(await evaluate(ui(action('全部替换'))+'.disabled'),true);
  await present('C2','5');
  await shot('xlsx-72-invalid-formula-rejected-before-write');
  await set('查找内容',',2');
  await set('替换为',',4');
  await click('预览替换');
  await results(2,2);
  assert.equal(await evaluate(ui(entry('C2')+' .sheet-find-before')+'?.textContent'),'=SUM(B2,2)');
  assert.equal(await evaluate(ui(entry('C2')+' .sheet-find-after')+'?.textContent'),'=SUM(B2,4)');
  assert.equal((await native(source)).C2.rawValue,'5');
  await shot('xlsx-72-formula-find-replacement-preview');
  await click('全部替换');
  await present('C2','7');
  await present('C3','9');
  await present('C4','6');
  await click('关闭');
  const history = label=>hit(label,'button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  await history('撤销');
  await present('C2','5');
  await present('C3','7');
  await present('A2','Yard Cedar');
  await history('撤销');
  await present('A2','Valve Cedar');
  await history('重做');
  await present('A2','Yard Cedar');
  await history('重做');
  await present('C2','7');
  await present('C3','9');
  await saveDocument();
  const saved=join(project,fixture);
  const parts=unzipSync(readFileSync(saved));
  const worksheet=Buffer.from(parts['xl/worksheets/sheet1.xml']).toString();
  assert.match(worksheet,/<(?:\w+:)?f>SUM\(B2,4\)<\/(?:\w+:)?f>/u);
  assert.match(worksheet,/<(?:\w+:)?f>SUM\(B4,2\)<\/(?:\w+:)?f>/u);
  await reopenSavedOffice(fixture,grid);
  await present('A2','Yard Cedar');
  await present('C2','7');
  const after=await native(source);
  assert.equal(after.A2.style.backgroundColor.toLowerCase(),'#ddeffc');
  assert.equal(after.C2.formula,'SUM(B2,4)');
  assert.equal(after.C3.formula,'SUM(B3,4)');
  assert.equal(after.C4.formula,'SUM(B4,2)');
  assert.equal((await native(other)).C2.formula,'SUM(B2,2)');
  if(savedChecklistSamples) copyFileSync(saved,join(savedChecklistSamples,'xlsx72-native-find-replace-reopened.xlsx'));
  await shot('xlsx-72-saved-replacements-reopened');
  passed('XLSX-E101','XLSX-E102','XLSX-E103','XLSX-E104','XLSX-E105','XLSX-E106',
    'XLSX-R021','XLSX-R023','XLSX-R024');
}
