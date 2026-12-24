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

const fixture = 'xlsx-57-retention-native-clipboard.xlsx';
const filteredFixture = 'pressure-only-29-pressure-register-filters.xlsx';
export const xlsxSelectionClipboardFixtures = [fixture,filteredFixture];
const sparseFixture = 'xlsx-02-sparse-grid-last-cell.xlsx';
export const xlsxAxisClipboardFixtures = [fixture,sparseFixture];
const grid = '.worksheet-grid:not([hidden])';
const name = '.worksheet-formula-editing > input:first-child';
const cell = ref => grid+' td[data-cell='+JSON.stringify(ref)+']';
const ribbon = caption => '.document-ribbon button[aria-label='+JSON.stringify(caption)+']';
const menu = caption => '[role=menuitem][aria-label='+JSON.stringify(caption)+']';
const marker = 'web application/x-mokrew-sheet-selection';

function clipboard(evaluate,until) {
  const token = ()=>evaluate(`navigator.clipboard.read().then(async items=>{
    const entry=items.find(item=>item.types.includes(${JSON.stringify(marker)}));
    return entry ? (await entry.getType(${JSON.stringify(marker)})).text() : '';
  })`);
  async function copyToken(copy) {
    // A previous workbook may have left a valid range marker on the system clipboard.
    const before = await token();
    await copy();
    return until(async () => {
      const current = await token().catch(() => '');
      return current && current !== before ? current : false;
    }, 'clipboard contains a new native selection marker');
  }
  return { token, copyToken };
}

export async function checkXlsxAxisClipboard({activeDocument,call,evaluate,hit,host,mouseClick,openOffice,pressEnter,project,
  reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,toggleMax,ui,until}) {
  const modifier = process.platform==='darwin' ? 4 : 2;
  const key = async (key,code,windowsVirtualKeyCode,modifiers=modifier)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code,windowsVirtualKeyCode,modifiers});
  };
  const status = async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const wait = (selector,description)=>until(()=>evaluate('Boolean('+ui(selector)+')'),description);
  const { copyToken } = clipboard(evaluate,until);
  const native = async(rowStart,columnStart,rowCount,columnCount)=>{
    const id = await activeDocument();
    const {content} = await host.runtime.dispatch('document.preview',{id,view:'grid',sheet:'workbook:sheet:1',
      rowStart,columnStart,rowCount,columnCount});
    return Object.fromEntries(content.rows.flatMap(row=>row.cells.map(({ref,value,rawValue,formula,textKind,styleId})=>
      [ref,{value,rawValue,formula,textKind,styleId}])));
  };
  const edit = async()=>{
    await hit('enable editing in the isolated worksheet','.document-mode[aria-label="编辑"]');
    await wait(name,'the worksheet Name Box is visible');
  };
  const currentGrid = async()=>{
    const revision = String((await status()).revision);
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision === '+JSON.stringify(revision)),'the sheet reflects its latest revision');
  };
  const locate = async(ref,active=ref)=>{
    await currentGrid();
    await pressEnter(name,ref);
    await wait(cell(active)+'.worksheet-active-cell','focus the worksheet address '+active);
  };
  // The name box displays the active cell and describes the entire selected axis.
  const scope = ref=>until(()=>evaluate(ui(name)+'?.getAttribute("aria-description") === '+JSON.stringify(ref)),
    'the worksheet scope is '+ref);
  const heading = (axis,index)=>grid+' [data-axis='+JSON.stringify(axis)+'][data-index='+JSON.stringify(String(index))+']';
  const history = caption=>hit(caption,'.office-quick-actions button:not(:disabled)[aria-label='+JSON.stringify(caption)+']');
  const save = async(file,label)=>{
    await saveDocument();
    await reopenSavedOffice(file,grid);
    if (savedChecklistSamples) copyFileSync(join(project,file),join(savedChecklistSamples,label));
  };
  async function copy(axis,index,range) {
    await wait(heading(axis,index),'render the target '+axis+' heading');
    await mouseClick(heading(axis,index));
    await scope(range);
    await copyToken(() => key('c','KeyC',67));
    await wait(grid+' .worksheet-copy-outline[data-sheet-copy="copy"]','show the whole-axis source boundary');
  }
  await resize(1720,990);
  await openOffice(fixture,grid);
  await edit();
  await locate('A2');
  const beforeRow = await native(1,1,12,12),initial = await status();
  await copy('row',2,'A2:XFD2');
  assert.match(await evaluate('navigator.clipboard.readText()'),/^4\t12\tWest intake\t/u);
  await locate('C10');
  await key('v','KeyV',86);
  await scope('A10:XFD10');
  await until(async()=>(await native(10,1,1,11)).B10?.formula==='A10*3','the formula translates within the pasted row');
  assert.equal((await status()).cursor,initial.cursor+1);
  const written = await native(1,1,12,12);
  assert.deepEqual(written.B10,{...beforeRow.B2,formula:'A10*3'});
  assert.deepEqual(written.K10,beforeRow.K2);
  assert.deepEqual(written.G5,beforeRow.G5);
  const options = grid+' .worksheet-paste-options:not([hidden])';
  await wait(options,'keep a reachable paste options anchor for the distant axis end');
  await mouseClick(options);
  assert.equal(await evaluate('Boolean('+ui('[role=menuitemradio][aria-label="转置"]')+')'),false);
  await hit('replace this whole-row paste with values','[role=menuitemradio][aria-label="仅数值"]');
  await until(async()=>{
    const {B10} = await native(10,1,1,11);
    return B10?.value==='12' && !B10.formula;
  },'whole-row result switches to typed decimal values');
  assert.equal((await status()).cursor,initial.cursor+1);
  await currentGrid();
  await wait(options,'the paste options are attached to the restored selection');
  await mouseClick(options);
  await wait('[role=menuitemradio][aria-label="仅数值"][aria-checked="true"]','the replacement menu reflects the newly selected paste mode');
  await hit('restore the full row paste','[role=menuitemradio][aria-label="保留源格式"]');
  try {
    await until(async()=>(await native(10,1,1,11)).B10?.formula==='A10*3','whole-row paste again retains formula and format');
  } catch (error) {
    const notice = await evaluate(ui('#notice')+'?.textContent');
    throw new Error(error.message+' '+JSON.stringify({notice,active:await evaluate(ui(name)+'?.value'),state:await status()}),{cause:error});
  }
  await shot('xlsx-visual-ui-027-full-row-paste-options');
  await history('撤销');
  await until(async()=>(await native(10,1,1,11)).B10?.value!==written.B10.value,'undo restores the previous sparse row');
  await history('重做');
  await until(async()=>(await native(10,1,1,11)).B10?.formula==='A10*3','redo restores the native row');
  const rowAfter = await native(1,1,12,12);
  await save(fixture,'xlsx-visual-ui-027-full-row-reopened.xlsx');
  assert.deepEqual(await native(1,1,12,12),rowAfter);

  await toggleMax(false);
  await openOffice(sparseFixture,grid);
  await edit();
  await locate('XFD1048576');
  const endpoint = await native(1_048_575,16_381,2,4);
  assert.equal(endpoint.XFD1048576.value,'SPARSE END / XFD1048576');
  const beforeColumn = await status();
  await copy('column',16384,'XFD1:XFD1048576');
  await locate('XFC1048576');
  await key('v','KeyV',86);
  await scope('XFC1:XFC1048576');
  await until(async()=>(await native(1_048_575,16_381,2,4)).XFC1048576?.value===endpoint.XFD1048576.value,
    'copy the authored sparse text a full column over at row 1048576');
  assert.equal((await status()).cursor,beforeColumn.cursor+1);
  const columnAfter = await native(1_048_575,16_381,2,4);
  assert.deepEqual(columnAfter.XFC1048576,endpoint.XFD1048576);
  assert.deepEqual(columnAfter.XFB1048576,endpoint.XFB1048576);
  assert.deepEqual(columnAfter.XFD1048576,endpoint.XFD1048576);
  await history('撤销');
  await until(async()=>(await native(1_048_575,16_381,2,4)).XFC1048576?.value!==endpoint.XFD1048576.value,
    'undo clears the added endpoint without changing the source');
  await history('重做');
  await until(async()=>(await native(1_048_575,16_381,2,4)).XFC1048576?.value===endpoint.XFD1048576.value,
    'redo restores the copied terminal cell');
  await locate('XFC1048576');
  await shot('xlsx-visual-ui-027-full-column-sparse-end');
  await save(sparseFixture,'xlsx-visual-ui-027-full-column-reopened.xlsx');
  assert.deepEqual(await native(1_048_575,16_381,2,4),columnAfter);
  console.log('XLSX-UI-027: full axes use the native clipboard; row formulas, paste replacement, and the last-row text survive undo, redo and saved reopen.');
}

export async function checkXlsxSelectionClipboard({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,
  hit,resize,toggleMax,project,savedChecklistSamples,host,pressEnter,mouseClick,ui,passed,call}) {
  const ready = (selector,caption) => until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const frame = () => evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  const { token, copyToken } = clipboard(evaluate,until);
  const shown = (ref,value) => until(()=>evaluate(ui(cell(ref))+'?.textContent.trim() === '+JSON.stringify(String(value))),ref+' renders '+value);
  const selectAddress = async (field, ref) => {
    const [first,last] = ref.split(':');
    await pressEnter(field,ref);
    if (ref==='F8:F9') {
      // Row 8 is filtered out. The formula bar still exposes the active address.
      const formula = '.worksheet-formula-editing > .worksheet-formula-input';
      await until(()=>evaluate(ui(formula)+'?.getAttribute("aria-description")?.split(" · ")[1] === "F8"'),
        'the hidden source cell F8 is active');
      assert.equal(await evaluate('Boolean('+ui(cell(first))+')'),false);
    } else await ready(cell(first)+'.worksheet-active-cell','focus '+first+' when selecting '+ref);
    if (last) {
      await until(()=>evaluate(ui(field)+'?.value === '+JSON.stringify(first)),'the name box shows '+first);
      await ready(cell(last)+'[aria-selected="true"]','the selection extends through '+last);
    }
  };
  const select = async ref => {
    await ready(name,'the native editor name box has mounted');
    const expected = String((await status()).revision);
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision === '+JSON.stringify(expected)),
      'the grid is current before clipboard selection');
    await selectAddress(name,ref);
    await frame();
  };
  const readGrid = async () => {
    const snapshot = await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:'workbook:sheet:1',
      rowStart:1,columnStart:1,rowCount:12,columnCount:15});
    return Object.fromEntries(snapshot.content.rows.flatMap(row=>row.cells.map(cell=>[cell.ref,cell])));
  };
  const model = async () => (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.workbook.sheets[0];
  const status = async () => host.runtime.dispatch('document.status',{id:await activeDocument()});
  const history = label => hit(label,'.office-quick-actions button:not(:disabled)[aria-label='+JSON.stringify(label)+']');
  let lastToken;
  async function nativeCopy(source) {
    await select(source);
    await ready(ribbon('复制选区'),'native range Copy button appears');
    lastToken = await copyToken(() => mouseClick(ribbon('复制选区')));
    await ready(grid+' .worksheet-copy-outline[data-sheet-copy="copy"]','the grid confirms the native source is registered');
  }
  async function paste(source,target,mode) {
    if (source) await nativeCopy(source);
    await select(target);
    await mouseClick(ribbon('选择性粘贴'));
    await ready(menu(mode)+':enabled','paste option '+mode+' is available');
    await mouseClick(menu(mode));
  }

  await resize(1700,1000);
  await openOffice(fixture,grid);
  await hit('enable native worksheet edits','.document-mode[aria-label="编辑"]');
  await ready(name,'editable workbook is ready');
  await nativeCopy('A2:B3');
  assert.equal(await evaluate('navigator.clipboard.readText()'),'4\t12\n5\t15');
  const copyOutline = grid+' .worksheet-copy-outline[data-sheet-copy="copy"]';
  await ready(copyOutline, 'the copied range has a dashed source boundary');
  assert.equal(await evaluate('getComputedStyle('+ui(copyOutline)+').borderLeftStyle'), 'dashed');
  const copying = await activeDocument();
  await hit('enter read mode while retaining a valid copied range','.document-mode[aria-label="只读"]');
  await ready('.worksheet-formula:not(.worksheet-formula-editing)','read view is active');
  await ready(copyOutline,'the native source mark survives a change of mode');
  assert.equal(await token(),lastToken);
  await hit('return to edit mode from the same workbook','.document-mode[aria-label="编辑"]');
  await ready(name,'the editing surface is active again');
  await ready(copyOutline,'editing preserves the same native copy source');
  assert.equal(await activeDocument(),copying);
  assert.equal(await token(),lastToken);
  await shot('xlsx-visual-063-copy-source');
  passed('XLSX-E059');

  const initial = await status();
  const beforeTarget = await readGrid();
  await paste(undefined,'H10:J10','仅数值');
  await until(()=>evaluate(ui('#notice')+'?.textContent.includes("尺寸与选区不同")'),
    'a two-by-two copy explains the incompatible one-by-three target');
  await ready(copyOutline,'the native source remains marked after the unsuccessful paste');
  assert.equal((await status()).revision,initial.revision);
  assert.deepEqual(await readGrid(),beforeTarget);
  await paste(undefined,'H10:I11','仅数值');
  try { await shown('H10',4) }
  catch (error) {
    const data = await readGrid(), snapshot = await status();
    throw new Error(error.message+' · '+JSON.stringify({revision:snapshot.revision,cursor:snapshot.cursor,mode:snapshot.mode,
      written:['H10','I10','H11','I11'].map(ref=>[ref,data[ref]?.rawValue,data[ref]?.textKind]),tokenRetained:await token()===lastToken,
      range:await evaluate(ui(name)+'?.value'),notice:await evaluate(ui('#notice')+'?.textContent')}),{cause:error});
  }
  await shown('I10',12);
  await shown('H11',5);
  await shown('I11',15);
  await ready(cell('H10')+'.worksheet-active-cell','the matched target starts from the top-left cell');
  await until(()=>evaluate(ui(name)+'?.value==="H10" && '+ui(name)+'?.getAttribute("aria-description")==="H10:I11"'),'the name box gives the active cell and full pasted extent');
  assert.equal((await status()).cursor,initial.cursor+1);
  await history('撤销');
  await until(async()=>(await readGrid()).H10?.value === beforeTarget.H10?.value,'undo restores all four original destinations');
  assert.deepEqual(await readGrid(),beforeTarget);
  await history('重做');
  await shown('I11',15);
  await shot('xlsx-visual-064-matched-paste-extent');

  const valueBase = await status();
  const originalValue = (await readGrid()).E7;
  await paste('B2','E7','仅数值');
  await shown('E7',12);
  await until(() => evaluate('!'+ui(copyOutline)), 'the completed native paste clears the consumed source');
  assert.equal((await readGrid()).E7.formula,undefined);
  assert.notEqual((await readGrid()).E7.style?.backgroundColor,'#c0e6d8');
  const pasteOptions = grid+' .worksheet-paste-options:not([hidden])';
  const option = label=>'[role=menuitemradio][aria-label='+JSON.stringify(label)+']';
  await ready(pasteOptions,'the pasted cell has a floating option at its actual result');
  await select('E7');
  const keyData = {key:'ArrowDown',code:'ArrowDown',windowsVirtualKeyCode:40,modifiers:9};
  await call('Input.dispatchKeyEvent',{...keyData,type:'keyDown'});
  await call('Input.dispatchKeyEvent',{...keyData,type:'keyUp'});
  await ready(option('仅公式'),'keyboard opens the actual floating paste options');
  await mouseClick(option('仅公式'));
  await until(async()=>(await readGrid()).E7?.formula==='D7*3','the floating formula choice replaces the previous value');
  assert.equal((await status()).cursor,valueBase.cursor+1);
  await ready(pasteOptions,'the replacement keeps options attached to the result');
  await shot('xlsx-visual-065-native-paste-result-options');
  await mouseClick(pasteOptions);
  await ready(option('仅数值'),'the last paste can change back to values');
  await mouseClick(option('仅数值'));
  await shown('E7',12);
  assert.equal((await status()).cursor,valueBase.cursor+1);
  await history('撤销');
  await until(async()=>JSON.stringify((await readGrid()).E7)===JSON.stringify(originalValue),'one undo restores the initial destination');
  await history('重做');
  await shown('E7',12);
  console.log('XLSX-065: keyboard-accessible options follow native paste; values and formulas replace one undo step.');
  passed('XLSX-E060');

  await paste('B2','E5','仅公式');
  await shown('E5',27);
  assert.equal((await readGrid()).E5.formula,'D5*3');
  assert.notEqual((await readGrid()).E5.style?.backgroundColor,'#c0e6d8');
  passed('XLSX-E061');

  await paste('B2','G5','仅格式');
  await until(async ()=> (await readGrid()).G5.style?.backgroundColor?.toLowerCase() === '#c0e6d8','named native target format paints on retained value');
  await shown('G5',777);
  assert.equal((await readGrid()).G5.formula,undefined);
  await until(() => evaluate(`(() => {
    const content = ${ui(cell('G5')+' .worksheet-cell-content')};
    return content && content.textContent.trim() === '777' && getComputedStyle(content).fontWeight === '700';
  })()`),'rendered G5 receives the bold style while retaining its original value');
  passed('XLSX-E062');

  await paste('B2','H6','仅数据验证');
  await until(async ()=> (await model()).dataValidations.some(rule=>rule.ranges.includes('H6')
    && rule.type==='whole' && rule.operator==='between' && rule.formula1==='0' && rule.formula2==='200'),
    'copied data validation applies to target without copying payload');
  await shown('H6',11);
  assert.equal((await readGrid()).H6.formula,undefined);
  passed('XLSX-E063');

  const original = await model();
  const width = (outline, column) => outline.layout.columns.find(entry=>column>=entry.min && column<=entry.max)?.width;
  await paste('A2:B3','J2','仅列宽');
  await until(async () => { const updated = await model(); return width(updated,10)===width(original,1) && width(updated,11)===width(original,2) },
    'native target columns acquire source widths');
  await shown('J2','Target widths');
  await shown('K2','Hardware note');
  passed('XLSX-E064');

  await paste('A6:B7','I8','转置');
  await shown('I8',105);
  await shown('J8',205);
  await shown('I9',17);
  await shown('J9',27);
  await until(()=>evaluate(ui(name)+'?.value==="I8" && '+ui(name)+'?.getAttribute("aria-description")==="I8:J9"'),'the transposed paste selects its real written area');
  passed('XLSX-E066');

  await shot('xlsx-57-native-clipboard-filled-targets');
  await saveDocument();
  const path = join(project,fixture);
  const packageXml = Buffer.from(unzipSync(readFileSync(path))['xl/worksheets/sheet1.xml']).toString();
  assert.match(packageXml,/<(?:\w+:)?f>D5\*3<\/(?:\w+:)?f>/u);
  assert.match(packageXml,/sqref="H6"/u);
  await reopenSavedOffice(fixture,grid);
  await shown('E5',27);
  await shown('E7',12);
  await shown('G5',777);
  await shown('J8',205);
  await shown('J9',27);
  await shown('H10',4);
  await shown('I11',15);
  const after = await model();
  assert.equal(width(after,10),width(original,1));
  assert.equal(width(after,11),width(original,2));
  assert.ok(after.dataValidations.some(rule=>rule.ranges.includes('H6')));
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx57-native-clipboard-reopened.xlsx'));
  await shot('xlsx-57-native-clipboard-reopened');
  await toggleMax(false);
  await openOffice(filteredFixture,grid);
  const current = await model();
  assert.equal(current.autoFilter.reference,'B4:H18');
  assert.equal(current.layout.rows.find(row=>row.row===8).hidden,true);
  assert.equal(current.manualHiddenRows.includes(8),false);
  const readerName = '.worksheet-formula:not([hidden]) > input:first-child';
  await selectAddress(readerName,'B7:B9');
  assert.equal(await evaluate('!'+ui(cell('B8'))),true);
  await frame();
  await hit('show the filtered view selection actions','.worksheet-display');
  await hit('show selection criteria',menu('定位条件'));
  await hit('select the visible parts of the filtered range',menu('仅选可见单元格'));
  await until(()=>evaluate(ui(readerName)+'?.value === "B7,B9"'),'Go To Special identifies the actual filtered selection');
  await mouseClick('.worksheet-display');
  await mouseClick(menu('复制可见单元格'));
  await until(()=>evaluate('navigator.clipboard.readText().then(text=>text === "WU-041\\nWU-070")'),
    'visible clipboard excludes the row hidden by the native pressure filter');
  await selectAddress(readerName,'B7:B9');
  await mouseClick('.worksheet-display');
  await mouseClick(menu('复制并包含隐藏行列'));
  await until(()=>evaluate('navigator.clipboard.readText().then(text=>text === "WU-041\\nWU-055\\nWU-070")'),
    'the exact excluded valve remains in the underlying filtered file');
  await shot('xlsx-57-filtered-visible-clipboard');
  passed('XLSX-V019');
  await hit('edit the filtered worksheet copy','.document-mode[aria-label="编辑"]');
  await select('B7:B9');
  const first = await status();
  const filteredValues = async () => (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:current.id,
    rowStart:7,columnStart:2,rowCount:3,columnCount:1})).content.rows.map(row=>String(row.cells[0].value));
  const before = await filteredValues();
  const prompt = '.sheet-paste-extent[aria-label="粘贴到 B7:B9"]';
  const initialPaste = async () => {
    await evaluate('navigator.clipboard.writeText("VISIBLE-A\\nFILTERED-B\\nVISIBLE-C")');
    await mouseClick(ribbon('选择性粘贴'));
    await ready(menu('仅数值')+':disabled','external text has no native cell values');
    await ready(menu('只粘贴文本')+':enabled','the three clipboard rows can be pasted as text');
    await mouseClick(menu('只粘贴文本'));
    await until(()=>evaluate(ui(prompt)+'?.textContent.includes("目标包含 1 个隐藏行")'),'paste discloses the filtered-out row');
  };
  await initialPaste();
  await shot('xlsx-visual-112-filtered-paste-scope');
  await hit('cancel pasting into the hidden row',prompt+' button[aria-label="取消"]');
  assert.equal((await status()).revision,first.revision);
  assert.deepEqual(await filteredValues(),before);
  await initialPaste();
  await hit('confirm all three logical rows',prompt+' button[aria-label="确认"]');
  await shown('B7','VISIBLE-A');
  await shown('B9','VISIBLE-C');
  assert.deepEqual(await filteredValues(),['VISIBLE-A','FILTERED-B','VISIBLE-C']);
  assert.equal((await status()).cursor,first.cursor+1);
  await history('撤销');
  await shown('B7',before[0]);
  assert.deepEqual(await filteredValues(),before);
  await history('重做');
  await shown('B7','VISIBLE-A');
  await paste('F8:F9','B7:B9','仅向可见格粘贴值');
  await shown('B7',52);
  await shown('B9',72);
  await until(()=>evaluate(ui(name)+'?.value.split(",").sort().join(",") === "B7,B9" && Boolean('
    +ui(cell('B7')+'.worksheet-active-cell')+')'),'only the two written areas are selected with B7 active');
  assert.deepEqual(await filteredValues(),['52','FILTERED-B','72']);
  assert.deepEqual([(await readGrid()).B7.textKind,(await readGrid()).B9.textKind],['number','number']);
  await history('撤销');
  await shown('B7','VISIBLE-A');
  assert.deepEqual(await filteredValues(),['VISIBLE-A','FILTERED-B','VISIBLE-C']);
  await history('重做');
  await shown('B7',52);
  assert.deepEqual(await filteredValues(),['52','FILTERED-B','72']);
  await shot('xlsx-visual-064-only-visible-targets');
  await saveDocument();
  if (savedChecklistSamples) copyFileSync(join(project,filteredFixture),join(savedChecklistSamples,'xlsx-visual-112-filtered-target-reopened.xlsx'));
  await reopenSavedOffice(filteredFixture,grid);
  await shown('B7',52);
  assert.deepEqual(await filteredValues(),['52','FILTERED-B','72']);
  assert.deepEqual([(await readGrid()).B7.textKind,(await readGrid()).B9.textKind],['number','number']);
  assert.equal((await model()).layout.rows.find(row=>row.row===8).hidden,true);
  console.log('XLSX-064 XLSX-112: filtered destination confirmation, visible-only native values, disjoint result, undo/redo and reopen checked.');
}
