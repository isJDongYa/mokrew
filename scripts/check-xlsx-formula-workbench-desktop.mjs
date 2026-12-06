import assert from 'node:assert/strict';
import {copyFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';

const fixture='xlsx-79-native-formula-workbench.xlsx';
const calculationFixture='xlsx-05-formula-references-and-errors.xlsx';
export const xlsxFormulaWorkbenchFixtures=[fixture,calculationFixture];
const grid='.worksheet-grid:not([hidden])';
const names='.worksheet-formula-editing > input:first-child';
const input='.worksheet-formula-editing > input:last-child';
const tip='.worksheet-formula-arguments:not([hidden])';
const syntax='.worksheet-formula-reference-text:not([hidden])';
const cell=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
const formula='=IF(A2>0,ROUND((A2+B2)/3,3),0)';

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
  })()`),name+' call points to '+active);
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
  await edit(formula,formula.indexOf(',3')+1);
  await argument('ROUND','num_digits');
  await wait(syntax,'formula reference colors are displayed in the input overlay');
  const paints=await evaluate(`[...${ui(syntax)}.querySelectorAll('[data-sheet-reference-color]')].map(node=>[
    node.textContent,node.dataset.sheetReferenceColor,getComputedStyle(node).color,
  ])`);
  assert.deepEqual(paints.map(item=>item[0]),['A2','A2','B2']);
  assert.equal(paints[0][1],paints[1][1]);
  assert.equal(paints[0][2],paints[1][2]);
  assert.notEqual(paints[1][2],paints[2][2]);
  for (const [ref,key,color] of [paints[0],paints[2]]) {
    assert.equal(await evaluate(ui(cell(ref))+'?.dataset.sheetReferenceColor'),key);
    assert.equal(await evaluate(`getComputedStyle(${ui(cell(ref))},'::before').borderTopColor`),color);
  }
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
  await argument('ROUND','num_digits');
  await wait(syntax,'R1C1 also paints reference tokens');
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:980,y:350});
  await shot('xlsx-79-r1c1-formula-addresses-and-editor');
  await mouseClick('.worksheet-formula-actions button[aria-label="确认输入"]');
  await present('C3','11.25');
  assert.equal((await source('C3')).formula,'ROUND((A3+B3)/4,2)+$A$2');
  await saveDocument();
  const saved=join(project,fixture);
  const parts=unzipSync(readFileSync(saved));
  assert.match(Buffer.from(parts['xl/workbook.xml']).toString(),/refMode="R1C1"/u);
  assert.match(Buffer.from(unzipSync(readFileSync(saved))['xl/worksheets/sheet1.xml']).toString(),
    /IF\(A2(?:&gt;|>)0,ROUND\(\(A2\+B2\)\/3,3\),0\)/u);
  await reopenSavedOffice(fixture,grid);
  await present('C2','4.667');
  await present('C3','11.25');
  assert.equal((await source('C2')).formula,formula.slice(1));
  assert.equal((await source('C3')).formula,'ROUND((A3+B3)/4,2)+$A$2');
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
  toggleMax,project,savedChecklistSamples,host,pressEnter,gridValue,valueOf,ui,passed}) {
  const mode = 'select[aria-label="计算方式"]';
  const formulas = '.document-ribbon [role=tab][aria-label="公式"]';
  const control = label => '.document-ribbon button[aria-label=' + JSON.stringify(label) + ']';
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
  await hit('edit the workbook calculation settings','.document-mode[aria-label="编辑"]');
  await hit('open the formula ribbon',formulas);
  const id = await activeDocument();
  const selectMode = async (target) => {
    await until(() => evaluate('Boolean('+ui(mode)+')'),'find calculation mode');
    await valueOf(mode,target);
    await until(async () => (await host.runtime.dispatch('document.preview',{ id,view:'workbench' }))
      .content.workbook.calculation?.mode === target,'set '+target+' calculation mode in the workbook AST');
  };
  await selectMode('manual');
  await edited('B5','28');
  await pick('B5');
  await pressEnter(input,'50');
  await edited('B5','50');
  await result('55');
  await hit('recalculate only the visible worksheet',control('重算当前工作表'));
  await result('77');
  await edited('B5','50');
  await pick('B5');
  await pressEnter(input,'61');
  await edited('B5','61');
  await pick('E4');
  await pressEnter(input,'=1/(B5-25)');
  await result('77');
  await hit('recalculate all worksheets',control('重新计算'));
  await result('88');
  await selectMode('auto');
  await edited('B5','61');
  await pick('B5');
  await pressEnter(input,'25');
  await edited('B5','25');
  await edited('E4','#DIV/0!');
  await result('52');
  await hit('display the authored worksheet formulas',control('显示公式'));
  await until(()=>evaluate(ui(cell('C4'))+'?.textContent.includes("SUM(Inputs!B4:B6)")'),'show authored formula in its grid cell');
  await shot('xlsx-05-show-formulas-numeric-cache');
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
  passed('XLSX-E162','XLSX-E163','XLSX-E164','XLSX-E165','XLSX-E170','XLSX-E171');
}
