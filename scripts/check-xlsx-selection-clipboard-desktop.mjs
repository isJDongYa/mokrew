import assert from 'node:assert/strict';
import {copyFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';

const fixture = 'xlsx-57-retention-native-clipboard.xlsx';
const filteredFixture = 'pressure-only-29-pressure-register-filters.xlsx';
export const xlsxSelectionClipboardFixtures = [fixture,filteredFixture];
const grid = '.worksheet-grid:not([hidden])';
const name = '.worksheet-formula-editing > input:first-child';
const cell = ref => grid+' td[data-cell='+JSON.stringify(ref)+']';
const ribbon = caption => '.document-ribbon button[aria-label='+JSON.stringify(caption)+']';
const menu = caption => '[role=menuitem][aria-label='+JSON.stringify(caption)+']';
const marker = 'web application/x-mokrew-sheet-selection';

export async function checkXlsxSelectionClipboard({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,
  hit,resize,toggleMax,project,savedChecklistSamples,host,pressEnter,mouseClick,ui,passed}) {
  const ready = (selector,caption) => until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const frame = () => evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  const token = () => evaluate(`navigator.clipboard.read().then(async items => {
    const item=items.find(item=>item.types.includes(${JSON.stringify(marker)}));
    return item ? (await item.getType(${JSON.stringify(marker)})).text() : '';
  })`);
  const shown = (ref,value) => until(()=>evaluate(ui(cell(ref))+'?.textContent.trim() === '+JSON.stringify(String(value))),ref+' renders '+value);
  const select = async ref => {
    await pressEnter(name,ref);
    await ready(cell(ref.split(':').at(-1))+'.worksheet-active-cell','select native cells '+ref);
    await frame();
  };
  const readGrid = async () => {
    const snapshot = await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:'workbook:sheet:1',
      rowStart:1,columnStart:1,rowCount:12,columnCount:15});
    return Object.fromEntries(snapshot.content.rows.flatMap(row=>row.cells.map(cell=>[cell.ref,cell])));
  };
  const model = async () => (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.workbook.sheets[0];
  let lastToken;
  async function nativeCopy(source) {
    await select(source);
    await ready(ribbon('复制选区'),'native range Copy button appears');
    await mouseClick(ribbon('复制选区'));
    const next = await until(async ()=> {
      const current = await token().catch(()=>'');
      return current && current !== lastToken ? current : false;
    },'clipboard receives a new trusted native range token');
    lastToken = next;
  }
  async function paste(source,target,mode) {
    await nativeCopy(source);
    await select(target);
    await mouseClick(ribbon('选择性粘贴'));
    await ready(menu(mode),'paste option '+mode+' is available');
    await mouseClick(menu(mode));
  }

  await resize(1700,1000);
  await openOffice(fixture,grid);
  await hit('enable native worksheet edits','.document-mode[aria-label="编辑"]');
  await ready(name,'editable workbook is ready');
  await nativeCopy('A2:B3');
  assert.equal(await evaluate('navigator.clipboard.readText()'),'4\t12\n5\t15');
  passed('XLSX-E059');

  await paste('B2','E7','仅数值');
  await shown('E7',12);
  assert.equal((await readGrid()).E7.formula,undefined);
  assert.notEqual((await readGrid()).E7.style?.backgroundColor,'#c0e6d8');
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
  await pressEnter(readerName,'B7:B9');
  await ready(cell('B9')+'.worksheet-active-cell','selected range spans the actual filtered-out row');
  assert.equal(await evaluate('!'+ui(cell('B8'))),true);
  await frame();
  await mouseClick('.worksheet-display');
  await mouseClick(menu('复制可见单元格'));
  await until(()=>evaluate('navigator.clipboard.readText().then(text=>text === "WU-041\\nWU-070")'),
    'visible clipboard excludes the row hidden by the native pressure filter');
  await mouseClick('.worksheet-display');
  await mouseClick(menu('复制并包含隐藏行列'));
  await until(()=>evaluate('navigator.clipboard.readText().then(text=>text === "WU-041\\nWU-055\\nWU-070")'),
    'the exact excluded valve remains in the underlying filtered file');
  await shot('xlsx-57-filtered-visible-clipboard');
  passed('XLSX-V019');
}
