import assert from 'node:assert/strict';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const name = 'xlsx-48-coating-register-styles.xlsx';
export const xlsxStyleFixtures = [name];
const address = ref => `.worksheet-grid td[data-cell="${ref}"]`;
const command = caption => `.document-ribbon [data-office-command=${JSON.stringify(caption)}]:not(:disabled)`;
const menu = caption => `[role=menuitem][aria-label=${JSON.stringify(caption)}]`;

export async function checkXlsxStyles({ openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
  hit, click, mouseClick, valueOf, resize, project, savedChecklistSamples, host, ui, waitForForm, pressEnter, tree }) {
  const { createXlsxDocumentSession } = await import(pathToFileURL(join(tree, 'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
  const file = join(project, name);
  const reopen = () => createXlsxDocumentSession(file, readFileSync(file));
  const model = session => [...session.ast().worksheets.values()][0];
  const cellStyle = (session, ref) => model(session).cellPresentations.get(ref).resolvedStyle;
  const cellSource = (session, ref) => model(session).cellPresentations.get(ref).styleSource;
  const styleBook = session => session.ast().textResources.styles;
  const before = reopen();
  assert.deepEqual(before.ast().parseDiagnostics, []);
  assert.equal(styleBook(before).cellStyleFormats[1].fontId, 3);
  assert.equal(styleBook(before).cellFormats[4].fontId, 4);
  assert.equal(styleBook(before).cellFormats[4].applyFont, false);
  assert.equal(styleBook(before).cellFormats[5].applyFont, true);
  assert.deepEqual(styleBook(before).namedStyles.map(style => style.name), ['Normal', 'Coating approved']);
  assert.equal(model(before).layout.normalFont.name, 'Carlito');
  assert.deepEqual(cellSource(before, 'D3'), { kind: 'row', cell: undefined, row: 4, column: 5 });
  assert.deepEqual(cellSource(before, 'C3'), { kind: 'cell', cell: 0, row: 4, column: undefined });
  assert.deepEqual(cellSource(before, 'D2'), { kind: 'column', cell: undefined, row: undefined, column: 5 });
  assert.equal(cellSource(before, 'A2').kind, 'default');
  assert.equal(cellStyle(before, 'B7').protection.hidden, true);
  assert.equal(cellStyle(before, 'C7').protection.locked, false);
  assert.equal(cellStyle(before, 'D2').protection.locked, true);
  assert.equal(model(before).cells.find(cell => cell.reference === 'B7').formula.text, 'B10+B11+39');
  assert.equal(cellStyle(before, 'B8').fill.foreground.tint, 0.4);
  assert.equal(cellStyle(before, 'C8').font.color.index, 0);
  assert.equal(before.ast().textResources.theme.fonts.major.latin, 'Arial');
  assert.equal(before.ast().textResources.theme.fonts.minor.latin, 'Menlo');
  assert.equal(cellStyle(before, 'D8').font.name, 'Arial');
  const tableStyle = styleBook(before).tableStyles.styles[0];
  assert.equal(tableStyle.table && tableStyle.pivot, true);
  assert.deepEqual(tableStyle.elements, [{ type: 'wholeTable', dxfId: 0 }, { type: 'firstRowStripe', size: 2, dxfId: 0 },
    { type: 'firstSubtotalRow', dxfId: 0 }]);
  const native = reopen();
  const sheetId = model(native).id;
  const edit = { kind: 'sheet.setRangeStyle', sheetId, range: 'B9', style: { font: { bold: true } } };
  assert.deepEqual(native.apply(edit).changedNodeIds, [`xlsx:range-format:${sheetId}:B9`]);
  assert.equal(native.state().legacyFallbackCount, 0);
  assert.equal(cellStyle(native, 'B9').font.bold, true);
  assert.equal(native.undo(), true);
  assert.equal(cellStyle(native, 'B9').font.bold, false);
  assert.equal(native.redo(), true);
  assert.equal(cellStyle(createXlsxDocumentSession(file, native.save()), 'B9').font.bold, true);

  await resize(1780, 1040);
  await openOffice(name, address('D9'));
  const paint = ref => evaluate(`(() => {
    const cell = ${ui(address(ref))};
    const text = cell.querySelector('.worksheet-cell-text');
    const css = getComputedStyle(cell), font = getComputedStyle(text);
    return { value: text.textContent, color: font.color, family: font.fontFamily, size: font.fontSize,
      weight: font.fontWeight, slant: font.fontStyle, decoration: font.textDecorationLine,
      background: css.backgroundColor, image: css.backgroundImage, line: css.borderLeftWidth,
      lines: text.childElementCount, left: parseFloat(text.style.left), top: parseFloat(text.style.top),
      align: text.firstElementChild.dataset.alignment, transform: text.style.transform, script: text.dataset.fontScript,
      diagonals: [...cell.querySelectorAll('.worksheet-cell-diagonal line')].map(line => line.dataset.direction) };
  })()`);
  const originalPaint = async () => {
    assert.deepEqual((await paint('B2')).diagonals, ['up', 'down']);
    assert.equal((await paint('B2')).background, 'rgb(216, 238, 231)');
    assert.match((await paint('B2')).family, /Georgia/);
    assert.match((await paint('C2')).family, /Courier New/);
    assert.match((await paint('D2')).family, /Courier New/);
    assert.match((await paint('D3')).family, /Georgia/);
    assert.match((await paint('C3')).family, /Carlito/);
    assert.match((await paint('B4')).image, /repeating-linear-gradient/);
    assert.match((await paint('C4')).image, /linear-gradient/);
    assert.equal((await paint('B5')).line, '2px');
    assert.ok((await paint('B6')).left > 18);
    assert.equal((await paint('B6')).align, 'left');
    assert.match((await paint('C6')).transform, /rotate\(-45deg\)/);
    assert.equal((await paint('B7')).value, '124');
    assert.equal((await paint('B8')).background, 'rgb(70, 177, 225)');
    assert.equal((await paint('C8')).color, 'rgb(56, 107, 42)');
    assert.match((await paint('D8')).family, /^["']?Arial["']?,/);
  };
  await originalPaint();
  await shot('xlsx-48-source-style-inheritance');
  await hit('open the native cell style editor', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'), 'the cell editor is ready');
  await hit('Home ribbon', '.document-ribbon-tabs [role=tab][aria-label="开始"]');
  const selectCell = async ref => {
    await click(address(ref));
    await until(() => evaluate('Boolean(' + ui(address(ref) + '.worksheet-active-cell') + ')'), 'the active style range is ' + ref);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  };
  const mutate = async (label, action, test) => {
    const id = await activeDocument();
    const initial = await host.runtime.dispatch('document.status', { id });
    await action();
    await until(async () => (await host.runtime.dispatch('document.status', { id })).revision > initial.revision && await test(), label);
  };
  const choose = (label, value, test) => mutate(label, async () => {
    await until(() => evaluate('Boolean(' + ui(command(label)) + ')'), label + ' is available in the ribbon');
    await valueOf(command(label), value);
  }, test);
  const toggle = (label, test) => mutate(label, () => hit(label, command(label)), test);
  const pick = (label, option, test) => mutate(option, async () => {
    await hit(label, command(label));
    await hit(option, menu(option));
  }, test);
  const b9 = () => paint('B9');
  await selectCell('B9');
  await choose('字体', 'Arial', async () => (await b9()).family.includes('Arial'));
  await choose('字号', '18', async () => (await b9()).size === '24px');
  await toggle('加粗', async () => (await b9()).weight === '700');
  await toggle('斜体', async () => (await b9()).slant === 'italic');
  await toggle('下划线', async () => (await b9()).decoration.includes('underline'));
  await pick('更多字体格式', '删除线', async () => (await b9()).decoration.includes('line-through'));
  await pick('更多字体格式', '上标', async () => (await b9()).script === 'superscript');
  await choose('字体颜色', '#912d38', async () => (await b9()).color === 'rgb(145, 45, 56)');
  await choose('填充颜色', '#edf5e6', async () => (await b9()).background === 'rgb(237, 245, 230)');
  await toggle('边框', async () => (await b9()).line === '1px');
  await toggle('右对齐', async () => (await b9()).align === 'right');
  const previousTop = (await b9()).top;
  await pick('垂直对齐', '顶部对齐', async () => (await b9()).top < previousTop);
  const previousLeft = (await b9()).left;
  await toggle('增加缩进', async () => (await b9()).left < previousLeft);
  await toggle('自动换行', async () => (await b9()).lines > 1);
  await toggle('锁定单元格', async () => await evaluate(ui(command('锁定单元格')) + '?.getAttribute("aria-pressed")') === 'false');
  await selectCell('C9');
  const palette = (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' })).content.workbook;
  assert.ok(palette.namedStyles?.some(style => style.name === 'Coating approved'), 'the live workbench exposes this workbook’s named style');
  assert.equal(await evaluate(`JSON.stringify([...document.querySelectorAll('.document-ribbon select')].map(item => [item.getAttribute('aria-label'), item.disabled, [...item.options].map(option => option.value)]))`).then(text =>
    JSON.parse(text).find(([label]) => label === '单元格样式')?.[1]), false, 'the named style selector is enabled');
  await choose('单元格样式', 'Coating approved', async () => (await paint('C9')).family.includes('Georgia'));
  await pick('更多字体格式', '下标', async () => (await paint('C9')).script === 'subscript');
  await pick('文字方向', '向上旋转 45°', async () => (await paint('C9')).transform.includes('rotate(-45deg)'));
  await selectCell('C4');
  await choose('填充颜色', '#ffeadc', async () => (await paint('C4')).image === 'none' && (await paint('C4')).background === 'rgb(255, 234, 220)');

  await selectCell('B9');
  await mutate('the format painter copies only formatting from B9 to D9', async () => {
    await hit('format painter', command('格式刷'));
    await until(()=>evaluate('Boolean('+ui('.worksheet-grid[data-format-painter]')+')'),'grid enters paint mode');
    await mouseClick(address('D9'));
  }, async () => (await paint('D9')).background === 'rgb(237, 245, 230)' && (await paint('D9')).value === 'Top coat pending');
  await saveDocument();
  if (savedChecklistSamples) copyFileSync(file, join(savedChecklistSamples, 'xlsx-48-ui-format-painted.xlsx'));
  const painted = reopen();
  assert.equal(model(painted).cells.find(cell => cell.reference === 'D9').styleIndex, model(painted).cells.find(cell => cell.reference === 'B9').styleIndex);
  await toggle('清除格式', async () => (await paint('D9')).family.includes('Courier New') && (await paint('D9')).value === 'Top coat pending');
  await shot('xlsx-48-native-cell-style-editor');
  await mutate('the edited differential format paints only the matched cell', async () => {
    await hit('conditional formatting manager', command('条件格式'));
    await hit('edit the authored rule', '.sheet-conditional-manager button[aria-label="编辑规则"]');
    for (const [label, value] of [['粗体','off'], ['斜体','on'], ['下划线','double']]) {
      await valueOf(`.sheet-conditional-manager select[aria-label="${label}"]`, value);
    }
    await evaluate(`(() => { const fill = ${ui('.sheet-conditional-manager input[aria-label="填充颜色"]')};
      fill.value = '#f7dc9e'; fill.dispatchEvent(new Event('input', {bubbles:true})); })()`);
    await evaluate(ui('.sheet-conditional-editor form') + '.requestSubmit()');
    await waitForForm();
  }, async () => (await paint('C10')).background === 'rgb(247, 220, 158)' && (await paint('C10')).slant === 'italic');
  assert.equal((await paint('C10')).color, 'rgb(25, 76, 76)');
  assert.equal((await paint('C10')).weight, '400');
  assert.match((await paint('C10')).decoration, /underline/);
  await pressEnter('.worksheet-formula > input:first-child', 'B10:B12');
  await mutate('native expression rules stripe the selected record range', async () => {
    await hit('alternating row formatting', command('交替行色'));
    await valueOf('.form-popover [aria-label="行填充颜色"]', '#dcebf8');
    await evaluate(ui('.form-popover form') + '.requestSubmit()');
    await waitForForm();
  }, async () => (await paint('B10')).background === 'rgb(220, 235, 248)' && (await paint('B12')).background === 'rgb(220, 235, 248)');
  assert.notEqual((await paint('B11')).background, 'rgb(220, 235, 248)');
  await hit('Page layout ribbon', '.document-ribbon-tabs [role=tab][aria-label="页面布局"]');
  await pick('配色主题', '暖土', async () => (await paint('B2')).color === 'rgb(165, 83, 55)');
  assert.notEqual((await paint('B8')).background, 'rgb(70, 177, 225)');
  assert.equal((await paint('C8')).color, 'rgb(56, 107, 42)');
  await mutate('the custom palette updates inherited font and fill', async () => {
    await hit('custom theme colors', command('自定义主题颜色'));
    assert.equal(await evaluate(ui('.form-popover [aria-label="强调色 1"]') + '.value'), '#a55337');
    await valueOf('.form-popover [aria-label="颜色方案名称"]', 'Coating release');
    await valueOf('.form-popover [aria-label="强调色 1"]', '#6e397c');
    await evaluate(ui('.form-popover form') + '.requestSubmit()');
    await waitForForm();
  }, async () => (await paint('B2')).color === 'rgb(110, 57, 124)');
  const finalTint = (await paint('B8')).background;
  await saveDocument();

  const after = reopen();
  assert.deepEqual(after.ast().parseDiagnostics, []);
  const edited = cellStyle(after, 'B9');
  assert.deepEqual([edited.font.name, edited.font.size, edited.font.bold, edited.font.italic, edited.font.underline, edited.font.strike,
    edited.font.verticalAlignment, edited.font.color.rgb], ['Arial', 18, true, true, 'single', true, 'superscript', 'FF912D38']);
  assert.equal(edited.fill.foreground.rgb, 'FFEDF5E6');
  for (const side of ['left', 'right', 'top', 'bottom']) assert.equal(edited.border[side].style, 'thin');
  assert.deepEqual([edited.alignment.horizontal, edited.alignment.vertical, edited.alignment.indent, edited.alignment.wrapText], ['right', 'top', 1, true]);
  assert.equal(edited.protection.locked, false);
  assert.equal(cellStyle(after, 'C9').namedStyle.name, 'Coating approved');
  assert.equal(cellStyle(after, 'C9').font.verticalAlignment, 'subscript');
  assert.equal(cellStyle(after, 'C9').alignment.textRotation, 45);
  assert.equal(cellSource(after, 'D9').kind, 'column');
  assert.deepEqual(styleBook(after).cellStyleFormats, styleBook(before).cellStyleFormats);
  assert.deepEqual(styleBook(after).tableStyles, styleBook(before).tableStyles);
  assert.deepEqual(styleBook(after).differentialFormats[0], styleBook(before).differentialFormats[0]);
  const revisedRule = model(after).conditionalFormattingRules.find(rule => rule.ranges[0] === 'C10');
  assert.notEqual(revisedRule.dxfId, 0);
  assert.equal(revisedRule.differentialStyle.font.color.rgb, 'FF194C4C');
  assert.equal(revisedRule.differentialStyle.font.underline, 'double');
  assert.equal(revisedRule.differentialStyle.font.italic, true);
  assert.equal(revisedRule.differentialStyle.font.bold, false);
  assert.equal(revisedRule.differentialStyle.fill.background.rgb, 'FFF7DC9E');
  assert.equal(model(after).conditionalFormattingRules.find(rule => rule.ranges[0] === 'B10:B12').formulas[0], 'MOD(ROW()-10,2)=0');
  assert.deepEqual(after.ast().textResources.theme.fonts, before.ast().textResources.theme.fonts);
  assert.equal(after.ast().textResources.theme.colorSchemeName, 'Coating release');
  assert.equal(after.ast().textResources.theme.colors.accent1.rgb, 'FF6E397C');
  const resultingParts = unzipSync(readFileSync(file));
  const sourceParts = unzipSync(before.serialize());
  for (const part of Object.keys(sourceParts).filter(part => !['xl/styles.xml', 'xl/worksheets/sheet1.xml', 'xl/theme/theme1.xml'].includes(part))) {
    assert.deepEqual(resultingParts[part], sourceParts[part], part);
  }
  assert.match(Buffer.from(resultingParts['xl/styles.xml']).toString('utf8'), /<x:vertAlign val="superscript"/);
  await reopenSavedOffice(name, address('D9'));
  assert.equal((await b9()).script, 'superscript');
  assert.equal((await b9()).color, 'rgb(145, 45, 56)');
  assert.ok((await b9()).lines > 1);
  assert.equal((await paint('C9')).script, 'subscript');
  assert.match((await paint('C9')).transform, /rotate\(-45deg\)/);
  assert.match((await paint('D9')).family, /Courier New/);
  assert.equal((await paint('B7')).value, '124');
  assert.equal((await paint('B2')).color, 'rgb(110, 57, 124)');
  assert.equal((await paint('B8')).background, finalTint);
  assert.equal((await paint('C10')).background, 'rgb(247, 220, 158)');
  assert.equal((await paint('B12')).background, 'rgb(220, 235, 248)');
  assert.notEqual((await paint('B11')).background, 'rgb(220, 235, 248)');
  if (savedChecklistSamples) copyFileSync(file, join(savedChecklistSamples, 'xlsx-48-ui-native-style-roundtrip.xlsx'));
  await shot('xlsx-48-native-style-reopened');
  passed('XLSX-P117', 'XLSX-P118', 'XLSX-P119', 'XLSX-P121', 'XLSX-P122', 'XLSX-P123', 'XLSX-P124', 'XLSX-P125',
    'XLSX-P126', 'XLSX-P127', 'XLSX-P128', 'XLSX-P129', 'XLSX-P131', 'XLSX-P132', 'XLSX-P133', 'XLSX-P284',
    ...Array.from({ length: 16 }, (_, index) => 'XLSX-E' + String(76 + index).padStart(3, '0')),
    'XLSX-E093', 'XLSX-E094', 'XLSX-E095', 'XLSX-E096', 'XLSX-E098', 'XLSX-E099', 'XLSX-E100');
}
