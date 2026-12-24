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
import test from 'node:test';
import { resolveObjectURL } from 'node:buffer';
import { documentImages } from '../dist/tree/node_modules/@mokrew/document/dist/ui/office-images.js';
import { createSlideSearch } from '../dist/tree/node_modules/@mokrew/growth.document.pptx/dist/ui/slide-search.js';
import { createSlideResources, previewSlideAssets } from '../dist/tree/node_modules/@mokrew/growth.document.pptx/dist/ui/slide-resources.js';
import { createSheetSelectionActions } from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/ui/sheet-selection-actions.js';
import { requiresDataValidation } from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/ui/sheet-validation.js';

const sample = { mime: 'image/png', base64: 'AAEC' };
const english = pair => pair[1];
const aborted = { name: 'AbortError' };

test('a late image or failed load cannot poison the current picture cache', async () => {
  let version = 1;
  const pending = [];
  const store = documentImages((key, revision) => {
    assert.equal(key, 'photo');
    assert.equal(revision, version);
    const read = Promise.withResolvers();
    pending.push(read);
    return read.promise;
  }, () => version);
  const old = store.url('echo-resource:photo');
  assert.equal(old, store.url('photo'));
  version++;
  store.clear();
  const current = store.url('photo');
  pending[0].resolve(sample);
  await assert.rejects(old, aborted);
  assert.equal(current, store.url('echo-resource:photo'));
  pending[1].reject(new Error('temporarily unavailable'));
  await assert.rejects(current, /unavailable/);
  const retry = store.url('photo');
  pending[2].resolve(sample);
  assert.equal(await retry, 'data:image/png;base64,AAEC');
  assert.deepEqual(await store.ready(), [{ status: 'fulfilled', value: await retry }]);
});

test('slide preview owns its URL and releases it on close, including in-flight cancellation', async () => {
  const page = new AbortController();
  const second = Promise.withResolvers();
  const scope = previewSlideAssets(page.signal, id => id === 'two' ? second.promise : Promise.resolve(new Blob(['one'])));
  const url = await scope.url('echo-resource:one');
  assert.equal(await resolveObjectURL(url).text(), 'one');
  assert.equal(await scope.url('one'), url);
  scope.url('two');
  const done = scope.ready();
  page.abort();
  second.resolve(new Blob(['two']));
  await assert.rejects(done, aborted);
  assert.equal(resolveObjectURL(url), undefined);
});

test('editor revision changes reject old resources without taking down a live show', async () => {
  let revision = 2;
  const delayed = Promise.withResolvers();
  const editor = createSlideResources({
    version: () => ({ revision }),
    read: async id => id === 'slow' ? delayed.promise : { mime: 'audio/mp4', base64: 'AAEC' },
  }, english);
  const view = new AbortController(), show = new AbortController();
  const live = editor.assets(view.signal, revision);
  const read = live.load('slow');
  const frozen = editor.assets(show.signal, revision, undefined, async () => sample, false, { source: show });
  const editorUrl = await editor.media('sound');
  assert.equal(resolveObjectURL(editorUrl).size, 3);
  revision++;
  editor.reset();
  delayed.resolve(sample);
  await assert.rejects(read, aborted);
  assert.equal(resolveObjectURL(editorUrl), undefined);
  assert.equal(await frozen.url('slow'), 'data:image/png;base64,AAEC');
  assert.equal(await frozen.ready(), 0);
  show.abort();
  await assert.rejects(frozen.load('slow'), aborted);
  editor.dispose();
});

test('an authorized linked movie is confined to one document, replaced on repick, released on disposal', () => {
  const a = createSlideResources({}, english), b = createSlideResources({}, english);
  const file = { path: '/local/movie #1.mp4', base64: 'AQID', mime: 'video/mp4' };
  const link = a.link(file);
  const first = a.linked(link);
  assert.equal(b.linked(link), undefined);
  assert.throws(() => a.link(file, 'file:///different.mp4'), /original linked video/);
  a.reset();
  assert.throws(() => a.link({ ...file, base64: '%' }, link));
  assert.equal(a.linked(link), first);
  assert.equal(resolveObjectURL(first).size, 3);
  a.link(file, link);
  assert.equal(resolveObjectURL(first), undefined);
  const second = a.linked(link);
  assert.equal(resolveObjectURL(second).size, 3);
  a.dispose();
  assert.equal(a.linked(link), undefined);
  assert.throws(() => a.link(file), aborted);
  assert.equal(resolveObjectURL(second), undefined);
});

function grid(read) {
  const controller = new AbortController();
  const writes = [];
  const host = {
    app: { language: 'en' }, document: { format: 'xlsx', id: 'book', mode: 'edit', revision: 7, cursor: 3 },
    selection: { sheet: 'one', cell: 'A1', range: 'A1' }, signal: controller.signal,
    sheets: () => [{ id: 'one' }, { id: 'two', name: 'Peer' }], workbook: { dateSystem: '1904' },
    scheduleRibbon() {},
    read, async write(command, anchor, input) {
      writes.push({ command, anchor });
      if (input) input.result = 'applied';
    },
  };
  return { host, controller, writes, actions: createSheetSelectionActions(host) };
}

test('grouped entry uses each destination format and writes a single AST batch', async () => {
  const { actions, writes } = grid(async ({ view, sheet }) => {
    assert.equal(view, 'grid');
    assert.equal(sheet, 'two');
    return { document: { revision: 7 }, content: { rows: [{ cells: [{ ref: 'A1', style: { numberFormat: '@' } }] }] } };
  });
  const result = await actions.commit('one', 'A1', '12.5%', undefined, { revision: 7, groupedSheets: ['two'] });
  assert.equal(result, 'applied');
  assert.deepEqual(writes.map(w => w.command), [{ kind: 'document.batch', commands: [
    { kind: 'sheet.setCell', sheet: 'one', cell: 'A1', value: 0.125 },
    { kind: 'sheet.setRangeStyle', sheetId: 'one', range: 'A1', style: { numberFormat: '0.00%' } },
    { kind: 'sheet.setCell', sheet: 'two', cell: 'A1', value: '12.5%' },
  ] }]);
});

test('closing a sheet while planning grouped entry leaves all worksheets unchanged', async () => {
  const plan = Promise.withResolvers();
  const { actions, controller, writes } = grid(() => plan.promise);
  const applied = actions.commit('one', 'A1', '42', undefined, { revision: 7, groupedSheets: ['two'] });
  controller.abort();
  plan.resolve({ document: { revision: 7 }, content: { rows: [] } });
  assert.equal(await applied, 'cancelled');
  assert.deepEqual(writes, []);
});

test('obsolete fill plans and a transfer whose source moved cannot overwrite a new selection', async () => {
  const plan = Promise.withResolvers();
  const { actions, host, writes } = grid(() => plan.promise);
  const fill = actions.fill({ mode: 'repeat' });
  const transfer = actions.transfer({ sheet: 'one', source: 'A1', destination: {row:2,column:1}, end:{row:2,column:1} });
  host.selection.range = 'B2';
  host.document.revision++;
  plan.resolve({ document: { revision: 7 }, content: { commands: [{ kind: 'sheet.setCell' }] } });
  await assert.rejects(fill, /workbook changed/);
  await transfer;
  assert.deepEqual(writes, []);
});

test('an obsolete audit cannot redraw arrows or show a menu after the user has left a cell', async () => {
  for (const leave of ['clear', 'clearDependents', 'cursor', 'revision', 'response', 'close']) {
    const started = Promise.withResolvers();
    const request = Promise.withResolvers();
    const { host, actions, controller, writes } = grid(async fields => {
      started.resolve(fields);
      return request.promise;
    });
    let task;
    host.app.act = action => { task = action() };
    host.app.popups = { menu: () => assert.fail('stale audit popup') };
    const painted = [];
    host.grid = { trace: traces => painted.push(traces) };
    actions.audit.run('dependents', { getBoundingClientRect: () => ({}) }, true);
    assert.deepEqual(await started.promise, { view: 'formulaAudit', sheet: 'one', cell: 'A1', direction: 'dependents' });
    if (leave === 'clear') actions.audit.clear();
    if (leave === 'clearDependents') {
      actions.audit.run(leave);
      assert.deepEqual(painted.splice(0), [[]]);
    }
    if (leave === 'cursor') host.selection.cell = 'B1';
    if (leave === 'revision') ++host.document.revision;
    if (leave === 'close') controller.abort();
    request.resolve({ document: { revision: leave === 'response' ? 6 : 7 }, content: { targets: [{ sheetId: 'one', start: 'A2' }] } });
    await task;
    assert.deepEqual(painted, []);
    assert.deepEqual(actions.audit.traces, []);
    assert.deepEqual(writes, []);
  }
});

test('batch validation checks the destination of a transfer and skips formatting-only changes', () => {
  const sheets = [{ id: 'one', dataValidations: [{ showErrorMessage: false }] },
    { id: 'two', dataValidations: [{ showErrorMessage: true }] }];
  const copy = { kind: 'sheet.copyRange', sheetId: 'one', destinationSheetId: 'two' };
  const batch = commands => ({ kind: 'document.batch', commands });
  assert.equal(requiresDataValidation(batch([batch([copy])]), sheets), true);
  assert.equal(requiresDataValidation(batch([{ ...copy, paste: 'formats' }, { ...copy, paste: 'validation' }]), sheets), false);
  assert.equal(requiresDataValidation({ ...copy, sheetId: 'two', destinationSheetId: 'one' }, sheets), false);
  assert.equal(requiresDataValidation({ kind: 'sheet.setTypedCell', sheet: 'two' }, sheets), true);
});

test('a slide search result must still match the session, AST snapshot and painted page', async () => {
  const controller = new AbortController();
  const documentRoot = Object.assign(new EventTarget(), { dataset: { currentDocumentRevision: '8' } });
  const requests = [], menus = [], tasks = [];
  const context = {
    documentRoot, lifetime: controller.signal,
    document: { id: 'one', mode: 'edit', revision: 8 }, snapshotRevision: 8,
    app: { language: 'en', act: run => tasks.push(run()), popups: { menu: (_, rows) => menus.push(rows) } },
    read: async fields => {
      const request = Promise.withResolvers();
      requests.push({ fields, request });
      return request.promise;
    },
    openPage: () => assert.fail('a stale search should not change the page'),
    edit: () => assert.fail('a stale search should not edit the AST'),
  };
  const anchor = { isConnected: true };
  const search = createSlideSearch(context);
  const result = { document: { id: 'one', revision: 8 }, content: { revision: 8, matches: [{ name: 'Title', page: 3 }] } };
  const earlier = search.show(anchor, 'older');
  const latest = search.show(anchor, 'latest', 3);
  assert.deepEqual(requests[1].fields, { view: 'search', query: 'latest', page: 3 });
  requests[1].request.resolve(result);
  await latest;
  requests[0].request.resolve(result);
  await earlier;
  assert.equal(menus.length, 1);
  const row = menus[0][0];
  assert.equal(row.label, 'Title');
  context.document.id = 'another';
  row.run();
  context.document.id = 'one';
  context.snapshotRevision++;
  row.run();
  context.snapshotRevision--;
  documentRoot.dataset.currentDocumentRevision = '7';
  row.run();
  documentRoot.dataset.currentDocumentRevision = '8';
  controller.abort();
  row.run();
  await Promise.all(tasks);
});
