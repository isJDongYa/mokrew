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

const fixture='xlsx-79-native-formula-workbench.xlsx';
const calculationFixture='xlsx-05-formula-references-and-errors.xlsx';
export const xlsxFormulaWorkbenchFixtures=[fixture,calculationFixture];
const grid='.worksheet-grid:not([hidden])';
const names='.worksheet-formula-editing > input:first-child';
const input='.worksheet-formula-editing > .worksheet-formula-input';
const tip='.worksheet-formula-arguments:not([hidden])';
const syntax='.worksheet-formula-reference-text:not([hidden])';
const cell=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
const formula='=IF(A2>0,ROUND((A2+B2)/3,3),0)';

export async function checkXlsxFormulaTracing({activeDocument,call,evaluate,gridValue,hit,host,mouseClick,openOffice,
  pressEnter,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,toggleMax,ui,until}) {
  const buttons='.document-ribbon button';
  const action=title=>buttons+'[aria-label='+JSON.stringify(title)+']:not(:disabled)';
  const result=title=>'[role=menuitem][aria-label='+JSON.stringify(title)+']';
  const arrow=kind=>grid+' .worksheet-trace-arrow[data-direction='+JSON.stringify(kind)+']';
  const trace='.worksheet-trace-navigation:not([hidden])';
  const revision=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const wait=(selector,description)=>until(()=>evaluate('Boolean('+ui(selector)+')'),description);
  const select=async ref=>{
    await wait(names,'the editable formula worksheet is ready');
    await pressEnter(names,ref);
    await wait(cell(ref)+'.worksheet-active-cell','the trace comes from the actual selected cell '+ref);
  };
  const open=async title=>{
    await hit('show the formula workbench','.document-ribbon [data-office-tab=formulas]');
    await hit(title,action(title));
  };
  const key=async(key,number)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode:number});
  };
  const read=async()=>{
    const {content}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',
      sheet:'workbook:sheet:1',rowStart:4,rowCount:2,columnStart:2,columnCount:2});
    return Object.fromEntries(content.rows.flatMap(row=>row.cells.map(cell=>[cell.ref,cell])));
  };

  await resize(1650,960);
  await openOffice(calculationFixture,grid);
  await gridValue('Calculations','C4','55');
  await hit('edit the formula workbook','.document-mode[aria-label="编辑"]');
  await select('C7');
  const original=await revision(),values=await read();
  await open('追踪引用单元格');
  await wait(arrow('precedents'),'direct command keeps arrows visible');
  assert.equal(await evaluate('Boolean('+ui(result('Calculations!C4'))+')'),false);
  await open('清除公式追踪');
  await until(()=>evaluate('!'+ui(arrow('precedents'))),'remove the direct trace');
  await open('引用位置列表');
  await wait(result('Calculations!C4'),'the same-sheet precedent has its actual address');
  await wait(arrow('precedents')+':not([data-other-sheet])','the same-sheet connection is drawn as a solid arrow');
  assert.ok(await evaluate(`parseFloat(${ui(arrow('precedents'))}?.style.width)>10`));
  await key('Escape',27);
  await until(()=>evaluate('!'+ui(arrow('precedents'))+' && !'+ui(trace)),'closing the result menu removes the same-sheet marks');
  await select('C4');
  await open('引用位置列表');
  const other='Inputs!B4:B6';
  await wait(result(other),'the cross-sheet precedent identifies both sheet and range');
  await wait(arrow('precedents')+'[data-other-sheet]','cross-sheet reference uses a separate dashed direction mark');
  await shot('xlsx-visual-110-cross-sheet-precedent');
  await mouseClick(result(other));
  await gridValue('Inputs','B4','12');
  await wait(cell('B6')+'[data-formula-trace~="precedents"]','the destination marks the end of the traced original range');
  const back=trace+' button[aria-label="返回追踪源格 Calculations!C4"]';
  await mouseClick(back);
  await wait(cell('C4')+'.worksheet-active-cell','return to the originating formula cell');
  assert.equal(await evaluate(ui(input)+'?.value'),'=SUM(Inputs!B4:B6)');
  assert.equal((await revision()).revision,original.revision);
  await mouseClick(trace+' button[aria-label="清除公式追踪"]');
  await until(()=>evaluate('!'+ui(trace)+' && !'+ui(arrow('precedents'))),'clearing the trace removes its navigation and arrows');
  await gridValue('Inputs','B4','12');
  await select('B4');
  await open('从属公式列表');
  await wait(result('Calculations!C4'),'a dependent can be followed back to its formula');
  await mouseClick(result('Calculations!C4'));
  await wait(cell('C4')+'[data-formula-trace~="dependents"]','the actual dependent is marked in the destination');
  await toggleMax(false);
  await openOffice(fixture,grid);
  await until(()=>evaluate('!'+ui(trace)+' && !'+ui(arrow('dependents'))),'the other workbook does not display foreign tracing');
  await toggleMax(false);
  await openOffice(calculationFixture,grid);
  await select('C4');
  await open('引用位置列表');
  await hit('follow the actual dependency again',result(other));
  await mouseClick(back);
  await pressEnter(input,'=SUM(Inputs!B4:B6)+1');
  await gridValue('Calculations','C4','56');
  await until(()=>evaluate('!'+ui(trace)+' && !'+ui(arrow('precedents'))),'committing a new formula clears stale tracing');
  const history=label=>hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  await history('撤销');
  await gridValue('Calculations','C4','55');
  await history('重做');
  await gridValue('Calculations','C4','56');
  await saveDocument();
  await reopenSavedOffice(calculationFixture,grid);
  await gridValue('Calculations','C4','56');
  const saved=await read();
  assert.equal(saved.C4.formula,'SUM(Inputs!B4:B6)+1');
  assert.equal(saved.C4.rawValue,'56');
  assert.deepEqual(saved.C4.style,values.C4.style);
  assert.deepEqual(saved.C5,values.C5);
  if (savedChecklistSamples) copyFileSync(join(project,calculationFixture),join(savedChecklistSamples,'xlsx-visual-110-formula-after-trace.xlsx'));
  console.log('XLSX-110: local and cross-sheet arrows, both dependency directions, source navigation, mark cleanup and native formula history verified.');
}

export async function checkXlsxFormulaWorkbench(context) {
  await checkFormulaEntry(context);
  await context.toggleMax(false);
  await checkCalculation(context);
}

async function checkFormulaEntry({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,hit,resize,call,
  project,savedChecklistSamples,host,pressEnter,mouseClick,ui,passed}) {
  const wait=(selector,caption)=>until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const present=(ref,value)=>until(()=>evaluate(ui(cell(ref))+'?.textContent.trim() === '+JSON.stringify(value)),ref+' renders '+value);
  const argument=(name,active)=>until(()=>evaluate(`(() => {
    const node=${ui(tip)};
    return node?.dataset.functionName===${JSON.stringify(name)}
      && node.querySelector('[data-active-argument]')?.textContent===${JSON.stringify(active)};
  })()`),name+' call points to '+active).catch(async error => {
    const state = await evaluate(`({
      value: ${ui(input)}?.value, caret: ${ui(input)}?.selectionStart, focus: document.activeElement?.outerHTML.slice(0, 270),
      mode: ${ui(grid)}?.dataset.entryMode, tip: document.querySelector('.worksheet-formula-arguments')?.outerHTML,
    })`);
    throw new Error(error.message+' '+JSON.stringify(state),{cause:error});
  });
  async function select(ref, cellRef=ref) {
    await until(()=>evaluate(`new Promise(resolve=>{
      const selector=${JSON.stringify(names)};
      const entry=document.querySelector(selector);
      requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(entry?.isConnected
        && entry===document.querySelector(selector) && entry.getBoundingClientRect().width>0)));
    })`),'the editable name box is attached and laid out');
    await pressEnter(names,ref);
    await wait(cell(cellRef)+'.worksheet-active-cell','worksheet selection '+ref);
  }
  async function edit(value,caret) {
    await evaluate(`(() => {
      const editor=${ui(input)};
      editor.focus();
      editor.value=${JSON.stringify(value)};
      editor.setSelectionRange(${caret},${caret});
      editor.dispatchEvent(new Event('input',{bubbles:true}));
    })()`);
  }
  const source=async ref=>{
    const native=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:'workbook:sheet:1',
      rowStart:1,columnStart:1,rowCount:6,columnCount:6});
    return native.content.rows.flatMap(row=>row.cells).find(item=>item.ref===ref);
  };

  await resize(1720,1000);
  await openOffice(fixture,grid);
  await present('C2','4.67');
  await hit('enter worksheet edit mode','.document-mode[aria-label="编辑"]');
  await wait(names,'worksheet formula tools are ready');
  await select('C2');
  const revision = async () => (await host.runtime.dispatch('document.status',{id:await activeDocument()})).revision;
  const beforeCompletion = await revision();
  const inline = grid+' .worksheet-cell-input';
  const list = '.worksheet-function-candidates';
  const chosen = name => list+' [role=option][aria-selected="true"][aria-label='+JSON.stringify(name)+']';
  const press = async (key,code) => {
    await call('Input.dispatchKeyEvent',{type:'keyDown',key,code:key,windowsVirtualKeyCode:code});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key,code:key,windowsVirtualKeyCode:code});
  };
  await call('Input.insertText',{text:'=ROU'});
  await wait(chosen('ROUND'),'typing a native function prefix opens completions at the in-cell caret');
  assert.deepEqual(await evaluate(`Array.from(${ui(list)}.querySelectorAll('[role=option]'),o=>o.getAttribute('aria-label'))`),
    ['ROUND','ROUNDBANK','ROUNDDOWN','ROUNDUP']);
  await press('ArrowDown',40);
  await wait(chosen('ROUNDBANK'),'Down highlights the bank rounding candidate');
  await press('ArrowDown',40);
  await wait(chosen('ROUNDDOWN'),'a second Down highlights the next function candidate');
  await press('ArrowUp',38);
  await wait(chosen('ROUNDBANK'),'Up returns to bank rounding');
  await press('ArrowUp',38);
  await wait(chosen('ROUND'),'Up returns to the first candidate');
  await press('Escape',27);
  await until(()=>evaluate('!'+ui(list)+' && '+ui(inline)+'?.value === "=ROU"'),'Escape dismisses candidates and retains the source draft');
  assert.equal(await revision(),beforeCompletion);
  await press('Escape',27);
  await present('C2','4.67');
  await select('C2');
  await call('Input.insertText',{text:'=ROU'});
  await wait(chosen('ROUND'),'the same prefix offers completions in a new draft');
  await press('F2',113);
  await until(()=>evaluate('document.activeElement === '+ui(input)+' && '+ui(input)+'?.value === "=ROU"'),
    'function completion follows the draft to the formula bar');
  await wait(chosen('ROUND'),'the formula bar offers the same candidate');
  await shot('xlsx-visual-046-formula-caret-completion');
  await press('Tab',9);
  await until(()=>evaluate(ui(input)+'?.value === "=ROUND()" && '+ui(input)+'.selectionStart===7 && !'+ui(list)),'Tab places the caret inside paired parentheses without committing a cell');
  await wait(cell('C2')+'.worksheet-active-cell','function completion keeps the original cell active');
  assert.equal(await revision(),beforeCompletion);
  await call('Input.insertText',{text:'14/3,3)'});
  await mouseClick('.worksheet-formula-actions button[aria-label="确认输入"]');
  await present('C2','4.667');
  assert.equal((await source('C2')).formula,'ROUND(14/3,3)');
  await hit('undo the completed function write','.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await present('C2','4.67');
  await select('C2');
  await call('Input.insertText',{text:'=COU'});
  await wait(chosen('COUNT'),'COUNT is ready to accept with Enter');
  await press('Enter',13);
  await until(()=>evaluate(ui(inline)+'?.value === "=COUNT(" && !'+ui(list)),'Enter accepts the function and stays in the draft');
  await press('Escape',27);
  await present('C2','4.67');
  console.log('XLSX-035 XLSX-046: caret-anchored completions follow the shared draft, and navigation, Escape, Tab and Enter have been checked.');
  await select('C2');
  await edit(formula,formula.indexOf(',3')+1);
  await argument('ROUND','小数位数');
  await wait(syntax,'formula reference colors are displayed in the input overlay');
  const paints=await evaluate(`[...${ui(syntax)}.querySelectorAll('[data-sheet-reference-color]')].map(node=>[
    node.textContent,node.dataset.sheetReferenceColor,getComputedStyle(node).color,
  ])`);
  assert.deepEqual(paints.map(item=>item[0]),['A2','A2','B2']);
  assert.equal(paints[0][1],paints[1][1]);
  assert.equal(paints[0][2],paints[1][2]);
  assert.notEqual(paints[1][2],paints[2][2]);
  const strokes=[];
  for (const [ref,key] of [paints[0],paints[2]]) {
    assert.equal(await evaluate(ui(cell(ref))+'?.dataset.sheetReferenceColor'),key);
    strokes.push(await evaluate(`getComputedStyle(${ui(cell(ref))},'::before').borderTopColor`));
  }
  assert.notEqual(strokes[0],strokes[1], 'different reference IDs use distinct grid strokes');
  await shot('xlsx-79-live-nested-function-argument-and-references');
  await edit(formula,formula.lastIndexOf(',0')+1);
  await argument('IF','[value_if_false]');
  await mouseClick('.worksheet-formula-actions button[aria-label="确认输入"]');
  await present('C2','4.667');
  assert.equal((await source('C2')).formula,formula.slice(1));
  assert.equal(await evaluate('Boolean('+ui(tip)+')'),false);
  const referenceMode = '.document-ribbon select[aria-label="引用样式"]';
  const firstColumn = grid+' .worksheet-column-heads [data-index="1"]';
  const value = (selector,expected)=>until(()=>evaluate(ui(selector)+'?.value === '+JSON.stringify(expected)),selector+' value '+expected);
  async function notation(target) {
    await hit('open formula ribbon','.document-ribbon [role="tab"][aria-label="公式"]');
    await wait(referenceMode,'the workbook style selector is present');
    await evaluate(`(() => {
      const select=${ui(referenceMode)};
      select.value=${JSON.stringify(target)};
      select.dispatchEvent(new Event('change',{bubbles:true}));
    })()`);
  }
  await notation('R1C1');
  await value(names,'R2C3');
  await until(()=>evaluate(ui(firstColumn)+'?.textContent.trim() === "1"'),'R1C1 renders a numeric column caption');
  await value(input,'=IF(RC[-2]>0,ROUND((RC[-2]+RC[-1])/3,3),0)');
  await select('R3C3','C3');
  await value(names,'R3C3');
  const editedR1C1='=ROUND((RC[-2]+RC[-1])/4,2)+R2C1';
  await edit(editedR1C1,editedR1C1.indexOf(',2')+1);
  await argument('ROUND','小数位数');
  await wait(syntax,'R1C1 also paints reference tokens');
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:980,y:350});
  await shot('xlsx-79-r1c1-formula-addresses-and-editor');
  await mouseClick('.worksheet-formula-actions button[aria-label="确认输入"]');
  await present('C3','11.25');
  assert.equal((await source('C3')).formula,'ROUND((A3+B3)/4,2)+$A$2');
  await select('R4C4','D4');
  const axisFormula = '=COUNT(C1:C1)+COUNT(R2:R2)';
  await edit(axisFormula,axisFormula.length);
  await wait(syntax,'the whole row and whole column have formula reference markers');
  assert.deepEqual(await evaluate(`[...${ui(syntax)}.querySelectorAll('[data-sheet-reference-color]')].map(node=>node.textContent)`),
    ['C1:C1','R2:R2']);
  await mouseClick('.worksheet-formula-actions button[aria-label="确认输入"]');
  await present('D4','5');
  assert.equal((await source('D4')).formula,'COUNT($A:$A)+COUNT($2:$2)');
  await hit('undo the whole-row and whole-column formula','.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await until(async()=> !(await source('D4'))?.formula,'undo restores the original D4');
  await hit('redo the axis reference formula','.office-quick-actions button[aria-label="重做"]:not(:disabled)');
  await present('D4','5');
  await shot('xlsx-visual-108-whole-row-and-column-formula');
  await saveDocument();
  const saved=join(project,fixture);
  const parts=unzipSync(readFileSync(saved));
  assert.match(Buffer.from(parts['xl/workbook.xml']).toString(),/refMode="R1C1"/u);
  assert.match(Buffer.from(unzipSync(readFileSync(saved))['xl/worksheets/sheet1.xml']).toString(),
    /IF\(A2(?:&gt;|>)0,ROUND\(\(A2\+B2\)\/3,3\),0\)/u);
  await reopenSavedOffice(fixture,grid);
  await present('C2','4.667');
  await present('C3','11.25');
  await present('D4','5');
  assert.equal((await source('C2')).formula,formula.slice(1));
  assert.equal((await source('C3')).formula,'ROUND((A3+B3)/4,2)+$A$2');
  assert.equal((await source('D4')).formula,'COUNT($A:$A)+COUNT($2:$2)');
  await until(()=>evaluate(ui(firstColumn)+'?.textContent.trim() === "1"'),'saved R1C1 address mode reopens');
  if(savedChecklistSamples) copyFileSync(saved,join(savedChecklistSamples,'xlsx79-native-formula-editor-reopened.xlsx'));
  await shot('xlsx-79-formula-editor-native-save-reopened');
  await hit('re-enter worksheet mode to restore A1','.document-mode[aria-label="编辑"]');
  await wait(names,'the workbook reopened in worksheet editing');
  await select('R3C3','C3');
  await notation('A1');
  await value(names,'C3');
  await until(()=>evaluate(ui(firstColumn)+'?.textContent.trim() === "A"'),'A1 restores lettered columns');
  await value(input,'=ROUND((A3+B3)/4,2)+$A$2');
  passed('XLSX-E148','XLSX-E149','XLSX-E152');
}

async function checkCalculation({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,hit,
  toggleMax,project,savedChecklistSamples,host,pressEnter,gridValue,valueOf,ui,passed,call}) {
  const mode = 'select[aria-label="计算方式"]';
  const formulas = '.document-ribbon [role=tab][aria-label="公式"]';
  const control = label => '.document-ribbon button[aria-label=' + JSON.stringify(label) + ']';
  const calculationStatus = '.worksheet-calculation-status';
  const calcState = state => until(()=>evaluate(ui(calculationStatus)+'?.dataset.state === '+JSON.stringify(state)),
    'the native calculation status is '+state);
  const summary = async (expected,metric='sum') => {
    await pressEnter(names,'C4,C6');
    await until(()=>evaluate(ui('.worksheet-summary:not([hidden]) [data-summary="'+metric+'"]')+'?.dataset.value === '+JSON.stringify(String(expected))),
      'the status total uses the visible calculated revision '+expected).catch(async error=>{
        await shot('xlsx-05-summary-'+metric+'-'+expected);
        const state=await evaluate(`({
          selection:${ui(names)}?.value,
          mode:${ui(calculationStatus)}?.dataset.state,
          cells:[${ui(cell('C4'))}?.textContent,${ui(cell('C6'))}?.textContent],
          totals:Array.from(document.querySelectorAll('.worksheet-summary [data-summary]'),n=>[n.dataset.summary,n.dataset.value])
        })`);
        throw new Error(error.message+' '+JSON.stringify(state),{cause:error});
      });
  };
  const history = label => hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  const pick = async (address) => {
    await until(async () => {
      if (!await evaluate('Boolean('+ui(cell(address)+'.worksheet-active-cell')+')')) {
        await pressEnter(names,address);
      }
      return evaluate('Boolean('+ui(cell(address)+'.worksheet-active-cell')+')');
    },'select input '+address);
  };
  const edited = (address,value) => gridValue('Inputs',address,value);
  const result = (value) => gridValue('Calculations','C4',value);
  await openOffice(calculationFixture,grid);
  await result('55');
  if (!await evaluate('Boolean('+ui(names)+')')) {
    await hit('edit the workbook calculation settings','.document-mode[aria-label="编辑"]');
  }
  await hit('open the formula ribbon',formulas);
  const id = await activeDocument();
  const status=()=>host.runtime.dispatch('document.status',{id});
  const selectMode = async (target) => {
    await until(() => evaluate('Boolean('+ui(mode)+')'),'find calculation mode');
    await valueOf(mode,target);
    await until(async () => (await host.runtime.dispatch('document.preview',{ id,view:'workbench' }))
      .content.workbook.calculation?.mode === target,'set '+target+' calculation mode in the workbook AST');
  };
  await selectMode('manual');
  await calcState('manual');
  await edited('B5','28');
  await pick('B5');
  await pressEnter(input,'50');
  await edited('B5','50');
  await result('55');
  await calcState('pending');
  await pressEnter(names,'C4,C6');
  await until(()=>evaluate(ui('.worksheet-summary:not([hidden]) [data-summary="unavailable"]')+'?.dataset.value === "2"'),
    'pending manual formula caches are identified and excluded from current totals');
  await summary(79,'cached');
  await shot('xlsx-visual-109-pending-manual-caches');
  await history('撤销');
  await edited('B5','28');
  await calcState('manual');
  await history('重做');
  await edited('B5','50');
  await result('55');
  await calcState('pending');
  await hit('recalculate only the visible worksheet',control('计算工作表'));
  await result('77');
  // The active sheet is fresh after an explicit pass even while other sheets remain pending.
  await summary(101);
  await until(()=>evaluate('!'+ui('.worksheet-summary:not([hidden]) :is([data-summary="unavailable"],[data-summary="cached"])')),
    'the recalculated worksheet no longer labels its own formulas as stale');
  await calcState('pending');
  await edited('B5','50');
  await pick('B5');
  await pressEnter(input,'61');
  await edited('B5','61');
  await pick('E4');
  await pressEnter(input,'=1/(B5-25)');
  await result('77');
  await summary(101,'cached');
  await hit('recalculate all worksheets',control('计算工作簿'));
  await result('88');
  await summary(112);
  await calcState('manual');
  await history('撤销');
  await result('77');
  await summary(101,'cached');
  await calcState('pending');
  await history('重做');
  await result('88');
  await calcState('manual');
  await edited('B5','61');
  await pick('B5');
  await pressEnter(input,'64');
  await edited('B5','64');
  await result('88');
  await calcState('pending');
  await selectMode('auto');
  await result('91');
  await summary(115);
  await until(()=>evaluate('!'+ui(calculationStatus)),'automatic mode removes the manual pending status');
  await edited('B5','64');
  await pick('B5');
  await pressEnter(input,'25');
  await edited('B5','25');
  await edited('E4','#DIV/0!');
  await result('52');
  await hit('display the authored worksheet formulas',control('显示公式'));
  await until(()=>evaluate(ui(cell('C4'))+'?.textContent.includes("SUM(Inputs!B4:B6)")'),'show authored formula in its grid cell');
  const visibleFormulaRevision=await status();
  await valueOf('.sheet-status-tools input[data-zoom]','145%');
  await until(()=>evaluate('getComputedStyle('+ui(grid)+').zoom === "1.45"'),'changing zoom keeps the formula worksheet mounted');
  const pageLines='.worksheet-view-switches button[aria-label="分页预览"]';
  await hit('show pagination around the displayed formulas',pageLines);
  await until(()=>evaluate(ui(pageLines)+'?.getAttribute("aria-pressed") === "true" && '+ui(cell('C4'))+'?.textContent.includes("SUM(Inputs!B4:B6)")'),
    'formula source remains visible with the page boundary layer');
  await pressEnter(names,'C4');
  await pick('C4');
  const key=async (key,windowsVirtualKeyCode)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
  };
  await key('F2',113);
  await until(()=>evaluate(ui('.worksheet-editing .worksheet-cell-input')+'?.value === "=SUM(Inputs!B4:B6)"'),
    'F2 opens the original expression in formula display mode');
  await key('Escape',27);
  assert.equal((await status()).revision,visibleFormulaRevision.revision);
  await shot('xlsx-05-show-formulas-numeric-cache');
  await hit('hide the page boundary layer','.worksheet-view-switches button[aria-label="普通"]');
  await hit('switch back to grid values',control('显示公式'));
  await result('52');
  await saveDocument();
  const path=join(project,calculationFixture);
  const packageParts=unzipSync(readFileSync(path));
  assert.match(Buffer.from(packageParts['xl/worksheets/sheet2.xml']).toString(),/<(?:x:)?v>#DIV\/0!<\/(?:x:)?v>/u);
  await reopenSavedOffice(calculationFixture,grid);
  await result('52');
  await edited('B5','25');
  await edited('E4','#DIV/0!');
  if(savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx05-calculated-formulas-reopened.xlsx'));
  await shot('xlsx-05-authored-calculation-and-error-reopened');
  await toggleMax(false);
  console.log('XLSX-109: manual stale result and statistics, current sheet and whole-workbook calculation, history and immediate automatic resume checked.');
  console.log('XLSX-051: formula display remains editable with its raw expression at 145% with page outlines, and switching back retains cache and native values.');
  passed('XLSX-E162','XLSX-E163','XLSX-E164','XLSX-E165','XLSX-E170','XLSX-E171');
}
