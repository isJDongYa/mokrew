import assert from 'node:assert/strict';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const name = 'xlsx-51-intake-supplies-preset-styles.xlsx';
export const xlsxPresetStyleFixtures = [name];
const cell = ref => `.worksheet-grid td[data-cell="${ref}"]`;

export async function checkXlsxPresetStyles({ openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
  hit, click, valueOf, resize, project, savedChecklistSamples, host, ui, gridValue, pressEnter, tree }) {
  const xlsx = join(tree, 'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime');
  const { createXlsxDocumentSession } = await import(pathToFileURL(join(xlsx, 'session.js')).href);
  const { xlsxPresetCellStyles, xlsxPresetTableStyles } = await import(pathToFileURL(join(xlsx, 'spreadsheet/styles.js')).href);
  const catalog = xlsxPresetCellStyles();
  const tableStyles = xlsxPresetTableStyles();
  assert.equal(catalog.size, 63);
  assert.equal(tableStyles.size, 144);
  assert.equal(catalog.get('heading 1').builtinId, 16);
  assert.equal(catalog.get('accent3').builtinId, 37);
  assert.equal(catalog.get('rowlevel_7').outlineLevel, 7);
  assert.equal(tableStyles.get('tablestylelight14').differentialFormats.length, 9);
  assert.equal(tableStyles.get('tablestyledark9').name, 'TableStyleDark9');
  const path = join(project, name);
  const source = readFileSync(path);
  const open = bytes => createXlsxDocumentSession(path, bytes);
  const original = open(source);
  assert.deepEqual(original.ast().parseDiagnostics, []);
  const [stock, report] = original.preview().workbook.sheets;
  assert.deepEqual(stock.tables.map(item => [item.name, item.styleRegions.name]), [
    ['IntakeSupply','TableStyleMedium9'], ['SpareSupply','Supply reserve bands'],
  ]);
  const custom = stock.tables[1].styleRegions.regions;
  assert.deepEqual([custom.firstRowStripe.size, custom.secondRowStripe.size], [2,1]);
  assert.equal(custom.headerRow.format.fill.foreground.rgb, 'FF21475C');
  const pivot = report.pivotTables[0];
  assert.equal(pivot.style.name, 'PivotStyleLight16');
  assert.equal(pivot.location.firstDataRow, 1);
  assert.ok(pivot.styleRegions.regions.firstSubtotalRow);
  assert.ok(pivot.styleRegions.regions.pageFieldLabels);
  assert.equal(original.ast().textResources.styles.namedStyles.length, 1);

  await resize(1780, 1040);
  await openOffice(name, cell('B3'));
  await gridValue('Intake supplies', 'A3', 'Supply');
  const paint = async ref => {
    const ready = () => evaluate('Boolean(' + ui(cell(ref) + ' .worksheet-cell-text') + ')');
    if (!await ready()) await pressEnter('.worksheet-formula > input:first-child', ref);
    await until(ready, 'the worksheet paints ' + ref);
    return evaluate(`(() => {
      const td = ${ui(cell(ref))}, s = getComputedStyle(td), text = td.querySelector('.worksheet-cell-text');
      return { value: text.textContent.trim(), bg: s.backgroundColor, fg: getComputedStyle(text).color, bold: getComputedStyle(text).fontWeight };
    })()`);
  };
  const tableColors = async () => {
    assert.deepEqual(await paint('A3'), { value:'Supply', bg:'rgb(21, 96, 130)', fg:'rgb(255, 255, 255)', bold:'700' });
    assert.notEqual((await paint('A4')).bg, (await paint('A5')).bg);
    assert.equal((await paint('F3')).bg, 'rgb(33, 71, 92)');
    assert.equal((await paint('F4')).bg, 'rgb(212, 231, 236)');
    assert.equal((await paint('F5')).bg, (await paint('F4')).bg);
    assert.equal((await paint('F6')).bg, 'rgb(243, 248, 250)');
    assert.equal((await paint('F7')).bg, (await paint('F4')).bg);
  };
  await tableColors();
  await shot('xlsx-51-builtin-and-authored-table-styles');
  await gridValue('Supply report', 'C7', '86');
  assert.equal((await paint('B3')).bg, 'rgb(193, 229, 245)');
  assert.equal((await paint('B7')).bold, '700');
  assert.equal((await paint('C7')).bg, (await paint('B3')).bg);
  assert.notEqual((await paint('B4')).bg, (await paint('B3')).bg);
  await shot('xlsx-51-builtin-pivot-table-style');
  await gridValue('Intake supplies', 'B14', 'Verified loading list');
  await hit('edit styles', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'), 'live worksheet editor');
  await hit('Home ribbon', '.document-ribbon-tabs [role=tab][aria-label="开始"]');
  const picker = '.document-ribbon select[aria-label="单元格样式"]';
  assert.equal(await evaluate(`Array.from(${ui(picker)}.options).filter(option => option.value).length`), 63);
  const assign = async (ref, label, check) => {
    await pressEnter('.worksheet-formula > input:first-child', ref);
    await until(() => evaluate('Boolean(' + ui(cell(ref) + '.worksheet-active-cell') + ')'), 'format target ' + ref);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
    const id = await activeDocument();
    const prior = (await host.runtime.dispatch('document.status', { id })).revision;
    await valueOf(picker, label);
    await until(async () => (await host.runtime.dispatch('document.status', { id })).revision > prior && check(await paint(ref)), 'applied ' + label);
  };
  await assign('B14', 'Good', style => style.bg === 'rgb(198, 239, 206)' && style.fg === 'rgb(0, 97, 0)');
  await assign('B15', 'Warning Text', style => style.fg === 'rgb(255, 0, 0)');
  await assign('B16', 'Currency', style => style.value === '$718.62');
  await shot('xlsx-51-imported-official-cell-styles');
  await saveDocument();
  const savedBytes = readFileSync(path);
  const saved = open(savedBytes);
  assert.equal(saved.ast().parseDiagnostics.length, 0);
  const cells = saved.ast().worksheets.get(stock.id).cellPresentations;
  assert.deepEqual(['B14','B15','B16'].map(ref => cells.get(ref).resolvedStyle.namedStyle.builtinId), [26,11,4]);
  assert.equal(cells.get('B16').displayValue, '$718.62');
  assert.equal(saved.ast().textResources.styles.namedStyles.length, 4);
  const before = unzipSync(source), after = unzipSync(savedBytes);
  for (const part of Object.keys(before).filter(part => !['xl/styles.xml','xl/worksheets/sheet1.xml'].includes(part))) {
    assert.deepEqual(after[part], before[part], part);
  }
  await reopenSavedOffice(name, cell('B3'));
  await gridValue('Intake supplies', 'B14', 'Verified loading list');
  await tableColors();
  assert.equal((await paint('B14')).bg, 'rgb(198, 239, 206)');
  assert.equal((await paint('B15')).fg, 'rgb(255, 0, 0)');
  assert.equal((await paint('B16')).value, '$718.62');
  await gridValue('Supply report', 'C7', '86');
  assert.equal((await paint('C7')).bg, 'rgb(193, 229, 245)');
  if (savedChecklistSamples) copyFileSync(path, join(savedChecklistSamples, 'xlsx-51-native-presets-roundtrip.xlsx'));
  passed('XLSX-P130', 'XLSX-P134');
}
