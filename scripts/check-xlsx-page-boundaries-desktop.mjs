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

const filename = 'xlsx-60-north-basin-print-images.xlsx';
export const xlsxPageBoundaryFixtures = [filename];
const grid = '.worksheet-grid';
const cell = ref => `${grid} td[data-cell="${ref}"]`;
const scale = '.document-ribbon [data-office-command="页面设置"]';
const rowLine = pos => `${grid} .worksheet-page-boundary[data-axis="row"][data-break-after="${pos}"][data-break-type="manual"]:not([hidden])`;
const columnLine = pos => `${grid} .worksheet-page-boundary[data-axis="column"][data-break-after="${pos}"][data-break-type="manual"]:not([hidden])`;
const automatic = grid + ' .worksheet-page-boundary[data-break-type="automatic"]:not([hidden])';
const printLines = '.worksheet-view-switches button[aria-label="分页预览"]';

export async function checkXlsxPageBoundaries({ openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot,
  passed, hit, mouseClick, pressEnter, valueOf, resize, project, savedChecklistSamples, host, call, ui, tree }) {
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
  await hit('page layout ribbon', '.document-ribbon [data-office-tab="layout"]');
  await hit('set scale to show automatic pagination', scale);
  const setup='dialog.sheet-page-setup[open]';
  await until(()=>evaluate('Boolean('+ui(setup)+')'),'sheet page setup');
  for(const [label,value] of [['缩放方式','scale'],['打印比例 (%)','150']]){
    const field=setup+' [aria-label="'+label+'"]';
    await valueOf(field,value);
    await evaluate(ui(field)+'.dispatchEvent(new Event("input",{bubbles:true}))');
  }
  await evaluate(ui(setup+' form')+'.requestSubmit()');
  await until(()=>evaluate('!'+ui(setup)),'close page setup');
  await hit('display page boundaries', printLines);
  await until(() => evaluate('Boolean(' + ui(automatic) + ' && ' + ui(rowLine(9)) + ' && ' + ui(columnLine(4)) + ')'), 'actual manual and automatic page boundaries');
  const visible = await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(automatic)}), line => ({
    axis: line.dataset.axis, position: Number(line.dataset.breakAfter), style: getComputedStyle(line, '::before').borderStyle,
    hit: line.matches('[data-draggable]'),
  }))`);
  assert.ok(visible.some(line => line.axis === 'column' && line.position < 4 && line.style.includes('dashed')));
  assert.ok(visible.every(line => !line.hit));
  assert.equal(await evaluate('getComputedStyle(' + ui(rowLine(9)) + ', "::before").borderStyle'), 'solid');
  const name = '.worksheet-formula > input:first-child';
  const entry = '.worksheet-formula-editing .worksheet-formula-input';
  const pageMark = '.worksheet-print-region:not([hidden]) .worksheet-page-watermark:not([hidden])';
  const outside = cell('B17')+' .worksheet-print-shade';
  const shownValue = value => until(()=>evaluate(ui(cell('B17'))+'?.textContent.trim() === '+JSON.stringify(value)),
    'the shaded cell displays '+value);
  const gap = session => session.readWorkbookView({view:'grid',sheet:sheetId,rowStart:17,rowCount:1,columnStart:1,columnCount:3}).rows;
  const originalGap = gap(read(source));
  await until(()=>evaluate('Boolean('+ui(pageMark)+' && '+ui(outside)+') && !'+ui(cell('B3')+' .worksheet-print-shade')),
    'page numbers and borders are shown while the gap between print areas is shaded');
  await shot('xlsx-visual-014-workbook-page-watermarks');
  await mouseClick(cell('B17'));
  await shownValue('Upper sump');
  await pressEnter(entry,'42');
  await shownValue('42');
  await hit('undo the test entry under the shading','button[aria-label="撤销"]:not(:disabled)');
  await shownValue('Upper sump');
  await hit('redo the test entry under the shading','button[aria-label="重做"]:not(:disabled)');
  await shownValue('42');
  await hit('restore the original gap before saving print settings','button[aria-label="撤销"]:not(:disabled)');
  await shownValue('Upper sump');
  await shot('xlsx-60-native-page-boundaries');
  const drag = async (line, targetCell, axis, cancel = false) => {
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
    const readout = line+' .worksheet-page-break-readout:not([hidden])';
    await until(()=>evaluate(ui(readout)+'?.value === '+JSON.stringify(axis==='row'?'分页在第 12 行后':'分页在 E 列后')),
      'the snapped destination is disclosed before moving the page break');
    const details = line+' .worksheet-page-break-details:not([hidden])';
    await until(()=>evaluate(ui(details)+'?.textContent.match(/第 [0-9]+ 页 [A-Z]+[0-9]+:[A-Z]+[0-9]+/u)?.[0]'),
      'the pending page number and exact native page extent are visible');
    assert.equal((await host.runtime.dispatch('document.status',{id})).revision,revision);
    if (cancel) await shot('xlsx-visual-013-pending-page-extent');
    if (cancel) {
      await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
      await call('Input.dispatchKeyEvent',{type:'keyUp',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
    }
    await call('Input.dispatchMouseEvent', { type:'mouseReleased', ...travel, button:'left', clickCount:1 });
    if (cancel) {
      assert.equal((await host.runtime.dispatch('document.status',{id})).revision,revision);
      return;
    }
    await until(async () => (await host.runtime.dispatch('document.status', { id })).revision > revision, 'native writer replaces the dragged page break');
  };
  await drag(rowLine(9), 'B13', 'row',true);
  assert.equal(await evaluate('Boolean('+ui(rowLine(9))+' && !'+ui(rowLine(12))+')'),true);
  await drag(rowLine(9), 'B13', 'row');
  await until(() => evaluate('Boolean(' + ui(rowLine(12)) + ')'), 'row page break is painted after row 12');
  await drag(columnLine(4), 'F3', 'column');
  await until(() => evaluate('Boolean(' + ui(columnLine(5)) + ')'), 'column page break is painted after column E');
  await hit('undo moving the column breakpoint','button[aria-label="撤销"]:not(:disabled)');
  await until(()=>evaluate('Boolean('+ui(columnLine(4))+' && '+ui(rowLine(12))+')'),'undo restores the column breakpoint only');
  await hit('undo moving the row breakpoint','button[aria-label="撤销"]:not(:disabled)');
  await until(()=>evaluate('Boolean('+ui(rowLine(9))+')'),'undo restores the original row breakpoint');
  await hit('redo moving the row breakpoint','button[aria-label="重做"]:not(:disabled)');
  await until(()=>evaluate('Boolean('+ui(rowLine(12))+')'),'redo restores the moved row breakpoint');
  await hit('redo moving the column breakpoint','button[aria-label="重做"]:not(:disabled)');
  await until(()=>evaluate('Boolean('+ui(columnLine(5))+')'),'redo restores the moved column breakpoint');
  await saveDocument();
  const saved = read(readFileSync(path));
  assert.deepEqual(gap(saved),originalGap);
  assert.deepEqual(saved.ast().parseDiagnostics, []);
  const sheet = saved.ast().worksheets.get(sheetId);
  assert.deepEqual(sheet.rowBreaks.breaks.map(v => [v.position,v.min,v.max,v.manual]), [[12,0,16_383,true]]);
  assert.deepEqual(sheet.columnBreaks.breaks.map(v => [v.position,v.min,v.max,v.manual]), [[5,0,1_048_575,true]]);
  const observed = view(saved).pageBreaks;
  assert.ok(observed.some(line => line.axis === 'row' && line.position === 12 && line.manual));
  assert.ok(observed.some(line => line.axis === 'column' && line.position === 5 && line.manual));
  assert.ok(observed.some(line => !line.manual));
  await reopenSavedOffice(filename, cell('B3'));
  if(!await evaluate('Boolean('+ui(printLines)+')'))await hit('edit the reopened workbook', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui(printLines) + ')'), 'the reopened worksheet has its page-line control');
  if (await evaluate(ui(printLines) + '.getAttribute("aria-pressed") !== "true"')) await hit('show the reopened worksheet boundaries', printLines);
  await until(() => evaluate('Boolean(' + ui(rowLine(12)) + ' && ' + ui(columnLine(5)) + ' && ' + ui(automatic) + ')'), 'saved manual and automatic page boundaries on reopen');
  await shot('xlsx-60-reopened-page-boundaries');
  await pressEnter(name,'G12');
  await until(()=>evaluate(ui(cell('G12')+'.worksheet-active-cell')+'?.dataset.cell === "G12"'),'the printed worksheet address is active');
  const viewport = grid+' .worksheet-scroll';
  const scroll = ()=>evaluate(`[${ui(viewport)}.scrollLeft,${ui(viewport)}.scrollTop]`);
  const location = await scroll();
  await hit('open paper layout from the worksheet preview','.office-quick-actions button[aria-label="打印预览"]');
  await until(()=>evaluate('Boolean('+ui('.worksheet-print:not([hidden]) .sheet-paper-surface')+')'),'the native worksheet paper layout opens');
  await hit('return explicitly to the normal worksheet grid','.worksheet-view-switches button[aria-label="普通"]');
  await until(()=>evaluate('Boolean('+ui(cell('G12')+'.worksheet-active-cell')+') && !'+ui(pageMark)+' && !'+ui(outside)),
    'the ordinary worksheet retains the selection and removes print decorations');
  assert.deepEqual(await scroll(),location);
  if (savedChecklistSamples) copyFileSync(path, join(savedChecklistSamples, 'xlsx-60-native-dragged-page-breaks-reopened.xlsx'));
  passed('XLSX-R073','XLSX-E303');
  console.log('XLSX-012 XLSX-013 XLSX-014: paper, normal and page-break grids, native page extents, outside shading, editability and reopened pagination checked.');
}
