import assert from 'node:assert/strict';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';

const filename = 'xlsx-60-north-basin-print-images.xlsx';
export const xlsxPageBoundaryFixtures = [filename];
const grid = '.worksheet-grid';
const cell = ref => `${grid} td[data-cell="${ref}"]`;
const scale = '.document-ribbon [data-office-command="打印缩放"]';
const rowLine = pos => `${grid} .worksheet-page-boundary[data-axis="row"][data-break-after="${pos}"][data-break-type="manual"]:not([hidden])`;
const columnLine = pos => `${grid} .worksheet-page-boundary[data-axis="column"][data-break-after="${pos}"][data-break-type="manual"]:not([hidden])`;
const automatic = grid + ' .worksheet-page-boundary[data-break-type="automatic"]:not([hidden])';
const printLines = 'button[aria-label="分页线"]';

export async function checkXlsxPageBoundaries({ openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot,
  passed, hit, valueOf, resize, project, savedChecklistSamples, host, call, ui, tree, waitForForm }) {
  const { createXlsxDocumentSession } = await import(pathToFileURL(join(tree, 'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
  const path = join(project, filename);
  const source = readFileSync(path);
  const read = bytes => createXlsxDocumentSession(path, bytes);
  const sheetId = read(source).ast().workbook.sheets[0].id;
  const view = session => session.readWorkbookView({ view: 'grid', sheet: sheetId, rowStart: 1, rowCount: 16,
    columnStart: 1, columnCount: 8, includePageBreaks: true });
  assert.deepEqual(view(read(source)).pageBreaks.map(line => [line.axis, line.position, line.manual]), [
    ['row', 9, true], ['column', 4, true],
  ]);
  await resize(1780, 950);
  await openOffice(filename, cell('B3'));
  await hit('open the page-break editor', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'), 'editable sheet');
  await hit('page layout ribbon', '.document-ribbon-tabs [role=tab][aria-label="页面布局"]');
  await hit('set scale to show automatic pagination', scale);
  await valueOf('.form-popover [aria-label="百分比"]', '150');
  await evaluate(ui('.form-popover form') + '.requestSubmit()');
  await waitForForm();
  await hit('display page boundaries', printLines);
  await until(() => evaluate('Boolean(' + ui(automatic) + ' && ' + ui(rowLine(9)) + ' && ' + ui(columnLine(4)) + ')'), 'actual manual and automatic page boundaries');
  const visible = await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(automatic)}), line => ({
    axis: line.dataset.axis, position: Number(line.dataset.breakAfter), style: getComputedStyle(line, '::before').borderStyle,
    hit: line.matches('[data-draggable]'),
  }))`);
  assert.ok(visible.some(line => line.axis === 'column' && line.position < 4 && line.style.includes('dashed')));
  assert.ok(visible.every(line => !line.hit));
  assert.equal(await evaluate('getComputedStyle(' + ui(rowLine(9)) + ', "::before").borderStyle'), 'solid');
  await shot('xlsx-60-native-page-boundaries');
  const drag = async (line, targetCell, axis) => {
    const point = await evaluate(`(() => {
      const line = ${ui(line)};
      const source = line.getBoundingClientRect(), target = ${ui(cell(targetCell))}.getBoundingClientRect();
      const x = ${axis === 'row' ? 'target.x + target.width * .5' : 'source.x + source.width * .5'};
      const y = ${axis === 'column' ? 'target.y + target.height * .5' : 'source.y + source.height * .5'};
      const hit = document.elementFromPoint(x,y);
      if (!line.contains(hit)) throw new Error('page break is not pointer reachable: ' + JSON.stringify({
        x,y, source: source.toJSON(), hit: hit?.outerHTML.slice(0,300), node:line.outerHTML,
      }));
      return { x,y, toX: ${axis === 'column' ? 'target.x' : 'x'}, toY: ${axis === 'row' ? 'target.y' : 'y'} };
    })()`);
    const id = await activeDocument();
    const revision = (await host.runtime.dispatch('document.status', { id })).revision;
    await call('Input.dispatchMouseEvent', { type:'mouseMoved', x:point.x, y:point.y });
    await call('Input.dispatchMouseEvent', { type:'mousePressed', x:point.x, y:point.y, button:'left', buttons:1, clickCount:1 });
    const travel = { x:point.toX, y:point.toY };
    await call('Input.dispatchMouseEvent', { type:'mouseMoved', ...travel, button:'left', buttons:1 });
    await call('Input.dispatchMouseEvent', { type:'mouseReleased', ...travel, button:'left', clickCount:1 });
    await until(async () => (await host.runtime.dispatch('document.status', { id })).revision > revision, 'native writer replaces the dragged page break');
  };
  await drag(rowLine(9), 'B13', 'row');
  await until(() => evaluate('Boolean(' + ui(rowLine(12)) + ')'), 'row page break is painted after row 12');
  await drag(columnLine(4), 'F3', 'column');
  await until(() => evaluate('Boolean(' + ui(columnLine(5)) + ')'), 'column page break is painted after column E');
  await saveDocument();
  const saved = read(readFileSync(path));
  assert.deepEqual(saved.ast().parseDiagnostics, []);
  const sheet = saved.ast().worksheets.get(sheetId);
  assert.deepEqual(sheet.rowBreaks.breaks.map(v => [v.position,v.min,v.max,v.manual]), [[12,0,16_383,true]]);
  assert.deepEqual(sheet.columnBreaks.breaks.map(v => [v.position,v.min,v.max,v.manual]), [[5,0,1_048_575,true]]);
  const observed = view(saved).pageBreaks;
  assert.ok(observed.some(line => line.axis === 'row' && line.position === 12 && line.manual));
  assert.ok(observed.some(line => line.axis === 'column' && line.position === 5 && line.manual));
  assert.ok(observed.some(line => !line.manual));
  await reopenSavedOffice(filename, cell('B3'));
  await until(() => evaluate('Boolean(' + ui(printLines) + ')'), 'the reopened worksheet has its page-line control');
  if (await evaluate(ui(printLines) + '.getAttribute("aria-pressed") !== "true"')) await hit('show the reopened worksheet boundaries', printLines);
  await until(() => evaluate('Boolean(' + ui(rowLine(12)) + ' && ' + ui(columnLine(5)) + ' && ' + ui(automatic) + ')'), 'saved manual and automatic page boundaries on reopen');
  await shot('xlsx-60-reopened-page-boundaries');
  if (savedChecklistSamples) copyFileSync(path, join(savedChecklistSamples, 'xlsx-60-native-dragged-page-breaks-reopened.xlsx'));
  passed('XLSX-R073','XLSX-E303');
}
