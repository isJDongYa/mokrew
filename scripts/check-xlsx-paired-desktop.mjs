import assert from 'node:assert/strict';
import {copyFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';

const fixture = 'xlsx-46-retention-grid-workbench.xlsx';
export const xlsxPairedFixtures = [fixture];
const primary = '.office-center > .document-body';
const secondary = '.worksheet-companion';
const grid = ' .worksheet-grid:not([hidden])';
const name = ' .worksheet-formula > input:first-child';
const cell = (root,ref) => root + grid + ' td[data-cell=' + JSON.stringify(ref) + ']';
const mode = name => '.document-mode[aria-label=' + JSON.stringify(name) + ']';
const viewTab = '.document-ribbon [data-office-tab=view]';
const menu = label => '[role=menuitem][aria-label=' + JSON.stringify(label) + ']';
const action = label => '.document-ribbon button[aria-label=' + JSON.stringify(label) + ']';
const pane = name => primary + ' .worksheet-pane[data-pane=' + JSON.stringify(name) + ']';

export async function checkXlsxPaired({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,hit,click,resize,project,
  savedChecklistSamples,host,pressEnter,valueOf,ui,passed,mouseClick}) {
  const wait = (selector,label) => until(() => evaluate('Boolean('+ui(selector)+')'),label);
  const read = (root,ref,expected) => until(() => evaluate(ui(cell(root,ref))+'?.textContent.trim() === '+JSON.stringify(expected)),root+' '+ref+' shows '+expected);
  const select = async (root,ref) => {
    await pressEnter(root+name,ref);
    await wait(cell(root,ref)+'.worksheet-active-cell',root+' has selection '+ref);
  };
  const open = async (caption) => {
    await hit('open workbook view command menu','.worksheet-companion-menu');
    await hit(caption,menu(caption));
    await wait(secondary+grid,'the second view loads a genuine worksheet');
  };
  const close = async () => {
    await hit('close the second workbook view',secondary+' .worksheet-companion-close');
    await until(() => evaluate('!'+ui(secondary)),'the first workbook remains open by itself');
  };

  await resize(1570,1000);
  await openOffice(fixture,primary+grid);
  await hit('enter XLSX edit mode',mode('编辑'));
  await wait(primary+' .worksheet-formula-editing','primary workbook is in editing mode');
  await select(primary,'B2');
  await hit('activate Workbook view ribbon',viewTab);
  const original = await activeDocument();
  await open('打开另一视图');
  await read(primary,'B2','10');
  await read(secondary,'B2','10');
  await select(secondary,'D62');
  assert.equal(await evaluate(ui(primary+name)+'.value'),'B2');
  const companionZoom = secondary+' .worksheet-companion-tools .zoom-controls input[data-zoom]';
  await valueOf(companionZoom,'125%');
  await until(() => evaluate(`getComputedStyle(${ui(secondary+grid)}).zoom === '1.25'`),'second view maintains its own worksheet scale');
  assert.equal(await evaluate(`getComputedStyle(${ui(primary+grid)}).zoom`),'1');
  assert.equal(await activeDocument(),original);
  passed('XLSX-E035');
  await close();

  await open('并排比较工作表');
  await read(primary,'B2','10');
  await read(secondary,'B2','15');
  const placement = await evaluate(`[
    ${ui(primary+grid)}.getBoundingClientRect().toJSON(),
    ${ui(secondary+grid)}.getBoundingClientRect().toJSON()
  ]`);
  assert.ok(placement[0].right <= placement[1].left && Math.abs(placement[0].top - placement[1].top) < 12);
  await shot('xlsx-paired-two-native-worksheets');
  passed('XLSX-E036');
  await close();
  await select(primary,'B2');
  await pressEnter(primary+' .worksheet-formula-editing > input:last-child','11');
  await read(primary,'B2','11');
  await select(primary,'D15');
  await hit('activate worksheet view controls',viewTab);
  await hit('apply native four pane split',action('拆分视图'));
  await wait(pane('bottomRight'),'split produces the bottom-right pane');
  await saveDocument();
  await reopenSavedOffice(fixture,primary+grid);
  await wait(pane('bottomRight'),'native split is reopened in the reader');
  const bottomRight = pane('bottomRight') + ' .worksheet-scroll';
  await until(() => evaluate(`${ui(bottomRight)}.scrollTop > 200 && Math.abs(${ui(bottomRight)}.scrollLeft) > 300`),
    'native split uses its independently persisted bottom-right origin before scrolling');
  const controls = name => '[data-worksheet-pane-zoom=' + JSON.stringify(name) + ']:not([hidden]) input';
  const focusPane = async name => {
    const scroll = pane(name)+' .worksheet-scroll';
    await mouseClick(scroll);
    await wait(controls(name),name+' owns the scale control when focused');
  };
  const scalar = name => evaluate(`getComputedStyle(${ui(pane(name)+' .worksheet-scaled-pane')}).zoom`);
  await focusPane('topLeft');
  await valueOf(controls('topLeft'),'130%');
  await until(async () => await scalar('topLeft') === '1.3','first pane renders at its adjusted scale');
  await focusPane('bottomRight');
  assert.equal(await evaluate(ui(controls('bottomRight')) + '.value'),'100%');
  await valueOf(controls('bottomRight'),'75%');
  await until(async () => await scalar('bottomRight') === '0.75','fourth pane renders at its own adjusted scale');
  assert.equal(await scalar('topLeft'),'1.3');
  assert.equal(await scalar('topRight'),'1');
  const frame = await evaluate(`[
    ...document.querySelectorAll(${JSON.stringify(primary+' .worksheet-pane')})
  ].map(item => [item.clientWidth,item.querySelector('.worksheet-scroll').getBoundingClientRect().width])`);
  assert.ok(frame.every(([parent,content])=>Math.abs(content-parent)<3));
  await focusPane('topLeft');
  assert.equal(await evaluate(ui(controls('topLeft')) + '.value'),'130%');
  await shot('xlsx-paired-independent-native-pane-zoom');
  const path = join(project,fixture);
  assert.match(Buffer.from(unzipSync(readFileSync(path))['xl/worksheets/sheet1.xml']).toString(),/<[^>]*pane [^>]*state="split"/u);
  const nativeView = await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'});
  assert.equal(nativeView.content.workbook.sheets[0].view.pane.state,'split');
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-paired-saved-native-split.xlsx'));
  passed('XLSX-R018');
}
