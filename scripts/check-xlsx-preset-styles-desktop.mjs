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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const name = 'xlsx-51-intake-supplies-preset-styles.xlsx';
export const xlsxPresetStyleFixtures = [name];
const cell = ref => `.worksheet-grid td[data-cell="${ref}"]`;

export async function checkXlsxPresetStyles({ openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
  hit, call, mousePoint, resize, project, savedChecklistSamples, host, ui, gridValue, pressEnter, tree }) {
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
  const picker = '.document-ribbon button[aria-label="单元格样式"]:not(:disabled)';
  const gallery = '.sheet-style-gallery[role=dialog]';
  const choice = label=>gallery+' [role=option][data-style-choice='+JSON.stringify(label)+']';
  const openGallery = async()=>{
    await hit('open the native cell style gallery',picker);
    await until(()=>evaluate('Boolean('+ui(gallery)+')'),'the preset cell swatches are visible');
  };
  const esc = async()=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
    await until(()=>evaluate('!'+ui(gallery)),'Escape dismisses the gallery');
  };
  const filter = async label=>{
    await call('Input.insertText',{text:label});
    await until(()=>evaluate('Boolean('+ui(choice(label))+')'),'find the style '+label);
  };
  await until(()=>evaluate('Boolean('+ui('.document-ribbon button[aria-label="单元格样式"]:not(:disabled)')+')'),'Home shows the named style control');
  await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  await openGallery();
  assert.equal(await evaluate(`document.querySelectorAll(${JSON.stringify(gallery+' [role=option]')}).length`),12);
  await until(()=>evaluate(`[...document.querySelectorAll(${JSON.stringify(gallery+' [role=option]')})]
    .every(node=>Math.abs(node.getBoundingClientRect().height-68)<1)`),'the swatches settle to matching thumbnail heights');
  await hit('expand the full preset style list',gallery+' .sheet-gallery-more');
  assert.equal(await evaluate(`document.querySelectorAll(${JSON.stringify(gallery+' [role=option]')}).length`),63);
  assert.ok(await evaluate(`(() => { const list=${ui(gallery+' .sheet-format-options')}; return list.scrollHeight>list.clientHeight; })()`));
  await esc();
  const assign = async (ref, label, check) => {
    await pressEnter('.worksheet-formula > input:first-child', ref);
    await until(() => evaluate('Boolean(' + ui(cell(ref) + '.worksheet-active-cell') + ')'), 'format target ' + ref);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
    const id = await activeDocument();
    const prior = (await host.runtime.dispatch('document.status', { id })).revision;
    await openGallery();
    await filter(label);
    if (label==='Good') {
      const at = await mousePoint(choice(label));
      await call('Input.dispatchMouseEvent',{type:'mouseMoved',...at});
      await until(()=>evaluate(ui(cell(ref)+' .worksheet-style-preview')+'?.style.backgroundColor === "rgb(198, 239, 206)"'),
        'hover previews the original built-in style using the workbook catalog');
      assert.equal((await host.runtime.dispatch('document.status',{id})).revision,prior);
      await esc();
      assert.equal(await evaluate('Boolean('+ui(cell(ref)+' .worksheet-style-preview')+')'),false);
      assert.equal((await host.runtime.dispatch('document.status',{id})).revision,prior);
      await openGallery();
      await filter(label);
    }
    await hit('apply the named cell style '+label,choice(label));
    await until(async () => (await host.runtime.dispatch('document.status', { id })).revision > prior && check(await paint(ref)), 'applied ' + label);
  };
  await assign('B14', 'Good', style => style.bg === 'rgb(198, 239, 206)' && style.fg === 'rgb(0, 97, 0)');
  await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  await until(()=>evaluate(ui(picker)+`?.getAttribute('aria-description')==='Good'`),'active cell reports the named style');
  await openGallery();
  await filter('Good');
  assert.equal(await evaluate(ui(choice('Good'))+'?.getAttribute("aria-selected")'),'true');
  await esc();
  await assign('B15', 'Warning Text', style => style.fg === 'rgb(255, 0, 0)');
  await pressEnter('.worksheet-formula > input:first-child','B14:B15');
  await until(()=>evaluate(ui(picker)+'?.getAttribute("aria-description") === "混合"'),'different named styles report their mixed state');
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
  console.log('XLSX-UI-020: preset swatch grid, full catalog, mix and checked state, hover rollback and native styles checked.');
  passed('XLSX-P130', 'XLSX-P134');
}
