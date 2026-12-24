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

const name = 'xlsx-80-viewport-chart-rendering.xlsx';
const chart = '.worksheet-grid .worksheet-drawing[data-chart-preview]';
const cell = reference => `.worksheet-grid td[data-cell="${reference}"]`;
const box = '.worksheet-formula > input:first-child';
export const xlsxChartViewportFixtures = [name];

export async function checkXlsxChartViewport({ openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until,
  gridValue, project, host, tree, ui, hit, pressEnter, resize, shot, passed, savedChecklistSamples }) {
  const { createXlsxDocumentSession } = await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
  const path = join(project,name);
  const original = readFileSync(path);
  const open = bytes => createXlsxDocumentSession(path,bytes);
  const native = open(original);
  const sheet = native.ast().workbook.sheets.find(item => item.name === 'Outline report');
  assert.equal(native.preview().workbook.sheets.find(item => item.id === sheet.id).drawings.find(value => value.chart).anchor.from.row,149);
  assert.deepEqual(native.ast().parseDiagnostics,[]);
  await resize(1560,810);
  await openOffice(name,cell('A1'));
  await hit('open Outline report', '.worksheet-tab[aria-label="Outline report"]');
  await until(() => evaluate('Boolean(' + ui(chart + '[data-chart-preview="waiting"]') + ')'), 'far chart exists without a canvas computation');
  assert.equal(await evaluate('Boolean(' + ui(chart + ' canvas') + ')'),false);
  await evaluate(`(() => {
    const idle = window.requestIdleCallback.bind(window);
    const cancel = window.cancelIdleCallback.bind(window);
    const state = window.xlsxChartIdleTest = { hold: true, jobs: new Map(), cancelled: [], callbacks: [] };
    let sequence = 0;
    window.requestIdleCallback = (run, options) => {
      if (!state.hold || run.name !== 'paintChart') return idle(run,options);
      const id = --sequence;
      state.jobs.set(id,run);
      state.callbacks.push(run);
      return id;
    };
    window.cancelIdleCallback = id => {
      if (state.jobs.delete(id)) state.cancelled.push(id);
      else cancel(id);
    };
    state.restore = () => {
      window.requestIdleCallback = idle;
      window.cancelIdleCallback = cancel;
    };
  })()`);
  const locate = async ref => {
    await pressEnter(box,ref);
    await until(() => evaluate('Boolean(' + ui(cell(ref) + '.worksheet-active-cell') + ')'), 'grid located ' + ref);
  };
  try {
    await locate('F150');
    await until(() => evaluate('window.xlsxChartIdleTest.jobs.size === 1 && Boolean(' + ui(chart + '[data-chart-preview="queued"]') + ')'),
      'the visible chart queues one idle job');
    await locate('A2');
    await until(() => evaluate('window.xlsxChartIdleTest.cancelled.length === 1 && window.xlsxChartIdleTest.jobs.size === 0'),
      'scrolling away cancels the real idle job');
    assert.equal(await evaluate(`(() => {
      for (const callback of window.xlsxChartIdleTest.callbacks) callback({ didTimeout: true, timeRemaining: () => 0 });
      return Boolean(${ui(chart + ' canvas')});
    })()`),false,'stale work cannot paint after cancellation');
    await shot('xlsx-80-offscreen-no-stale-canvas');
  } finally { await evaluate('window.xlsxChartIdleTest.restore()') }
  await locate('F150');
  await until(() => evaluate('Boolean(' + ui(chart + '[data-chart-preview="painted"] canvas') + ')'), 'visible chart actually paints');
  const pixels = await evaluate(`(() => {
    const canvas=${ui(chart + ' canvas')};
    const data=canvas.getContext('2d').getImageData(0,0,canvas.width,canvas.height).data;
    let count=0;
    for (let offset=0;offset<data.length;offset+=4) if (data[offset+3] && Math.max(data[offset],data[offset+1],data[offset+2])-Math.min(data[offset],data[offset+1],data[offset+2]) > 55) count++;
    return count;
  })()`);
  assert.ok(pixels > 1000,'painted plot contains authored series marks');
  await shot('xlsx-80-visible-canvas');
  await hit('edit the rendered workbook','button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'),'native worksheet editor is painted');
  await locate('D188');
  const id = await activeDocument();
  const prior = (await host.runtime.dispatch('document.status',{id})).revision;
  await pressEnter('.worksheet-formula-input','Viewport proof');
  await until(async () => (await host.runtime.dispatch('document.status',{id})).revision > prior,'native data cell saves separately');
  await saveDocument();
  const written = open(readFileSync(path));
  assert.equal(written.ast().worksheets.get(sheet.id).cells.find(c => c.reference === 'D188').content.value.text,'Viewport proof');
  assert.equal(written.preview().workbook.sheets.find(item => item.id === sheet.id).drawings.find(value => value.chart).anchor.from.row,149);
  assert.deepEqual(written.readPart('xl/drawings/drawing1.xml'),native.readPart('xl/drawings/drawing1.xml'));
  await reopenSavedOffice(name,'.worksheet-grid:not([hidden])');
  await hit('select Outline report after reopen','.worksheet-tab[aria-label="Outline report"]');
  await locate('F150');
  await until(() => evaluate('Boolean(' + ui(chart + '[data-chart-preview="painted"] canvas') + ')'),'reopened native chart paints from the worksheet');
  await locate('D188');
  await gridValue('Outline report','D188','Viewport proof');
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-80-chart-viewport-reopened.xlsx'));
  passed('XLSX-R083');
}
