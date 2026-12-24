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
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

const fixture = 'xlsx-01-operations-workbook.xlsx';
export const resourceViewFixtures = [fixture];
const grid = '.worksheet-grid:not([hidden])';
const active = '.tab[data-file-tab=true][data-active=true]';
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const child = index => ':workbook:sheet:' + index + ':grid';

export async function checkResourceView({ workspace, firstChat, secondChat, project, host, call, rail, selectChat,
  evaluate, ui, until, shot, resize, activeDocument, hit, mousePoint, gridValue, pressEnter, homeFor, waitForFolder, savedChecklistSamples, tree }) {
  const session = { workspace: workspace.id, session: firstChat.id };
  const home = { workspace: workspace.id, homeWorkspace: workspace.id };
  let scope = session;
  const { tree: treeId, defaultWorkspaceId: other } = host.runtime.snapshot();
  assert.ok(other && other !== scope.workspace);
  const source = readFileSync(join(project, fixture));
  const name = 'Resource.xlsx';
  const dispatch = (method, params) => host.runtime.dispatch(method, params);
  const list = async () => (await dispatch('workbench.list')).find(r => r.kind === 'editors' && r.slot === (scope.session ?? 'home:' + workspace.id))?.value.files ?? [];
  const status = id => dispatch('document.status', { ...scope, id });
  const wait = selector => until(() => evaluate('Boolean(' + ui(selector) + '?.getClientRects().length)'), selector);
  const prefix = 'mokrew:' + treeId;
  const pathKey = (workspace, path) => prefix + ':document-sheet-file:' + JSON.stringify([workspace, path]);
  const read = key => evaluate('Object.fromEntries(Object.entries(localStorage).filter(([k]) => k === ' +
    JSON.stringify(key) + ' || k.startsWith(' + JSON.stringify(key + ':') + ')))');
  const seed = values => evaluate('Object.entries(' + JSON.stringify(values) + ').forEach(([k,v]) => localStorage.setItem(k,v))');
  const result = { build: readFileSync(join(tree, 'tree-lock.sha256'), 'utf8').trim(), source: hash(source), cases: [] };
  const report = () => {
    if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'resource-view.json'), JSON.stringify(result, null, 2) + '\n');
  };

  async function pane(view) {
    if (!await evaluate('Boolean(' + ui('#activity [data-rail-view=' + view + '][aria-pressed=true]') + ')')) await rail(view);
  }
  async function reload() {
    const previous = await until(() => evaluate("performance.getEntriesByType('navigation')[0].loadEventEnd && performance.timeOrigin"), 'page loaded');
    await call('Page.reload');
    await until(() => evaluate('Boolean(performance.timeOrigin !== ' + previous +
      ' && window.mokrew && document.querySelector("#activity [data-rail-view=files]"))'), 'workbench remounted');
    await pane('sessions');
    if (scope === home) await homeFor(workspace.id);
    else {
      await wait('[data-session="' + scope.session + '"] .tree-label');
      await selectChat(scope.session);
    }
  }
  async function ready(filename) {
    await wait(active + ' button.title[aria-label=' + JSON.stringify(filename) + ']');
    await wait(grid + ' td.worksheet-active-cell');
    return activeDocument();
  }
  async function openResource() {
    await hit('open workbook attachment', '.composer-attachment[data-reference-kind=resource] button[aria-label="' + name + '"]');
    const id = await ready(name);
    assert.equal((await status(id)).path, undefined);
    const tab = await until(async () => (await list()).find(tab => tab.resource === id), 'attachment tab');
    assert.equal(tab.path, undefined);
    return id;
  }
  async function select(sheet, cell) {
    await gridValue(sheet, cell);
    await pressEnter('.worksheet-formula > input:first-child', cell);
    await wait(grid + ' td.worksheet-active-cell[data-cell="' + cell + '"]');
  }
  async function close() {
    await hit('close workbook tab', active + ' .tab-close');
    await until(async () => await evaluate('!' + ui(active)) && !(await list()).length, 'tab removed from workbench');
  }
  async function save(filename, id) {
    const at = await mousePoint(active + ' button.title');
    for (const type of ['mousePressed', 'mouseReleased']) await call('Input.dispatchMouseEvent', { type, ...at, button: 'right', clickCount: 1 });
    await hit('save as', '.sheet-file-tab-menu button[aria-label="另存为"]');
    const field = '.path-picker[open] .path-picker-details input';
    await wait(field);
    await waitForFolder(project);
    await evaluate(ui(field) + '.value=' + JSON.stringify(filename) + ';' + ui(field) + '.dispatchEvent(new Event("input",{bubbles:true}))');
    await hit('accept', '.path-picker[open] .path-picker-accept:not(:disabled)');
    assert.equal(await ready(filename), id);
    const path = join(project, filename);
    assert.equal((await status(id)).path, path);
    await until(async () => (await list()).some(tab => tab.resource === id && tab.path === path), 'saved tab in workbench');
    assert.equal(hash(readFileSync(path)), result.source);
  }
  async function position(label, expected, screenshot = false) {
    const actual = await evaluate('[' + ui('.worksheet-tab[aria-selected=true]') + '.ariaLabel,' +
      ui(grid + ' td.worksheet-active-cell') + '.dataset.cell]');
    const id = await activeDocument();
    result.cases.push({ label, id, actual, expected });
    console.log(label, id, ...actual);
    if (screenshot) await shot('xlsx-' + label);
    return actual;
  }

  const asset = await dispatch('resource.upload', { workspace: scope.workspace, name, base64: source.toString('base64') });
  const value = { text: '', references: [{ kind: 'resource', id: asset.id }] };
  await dispatch('workbench.save', { ...session, slot: firstChat.id, kind: 'composer', value });
  await dispatch('workbench.save', { workspace: workspace.id, slot: 'new:workspace:' + workspace.id, kind: 'composer', value });
  result.resource = asset.id;
  await resize(1510, 850);
  await reload();
  const original = ['Summary', 'A1'];
  const selected = ['Stations', 'B3'];
  const cases = { first: selected, continued: ['Stations', 'D4'], preferred: ['Readings', 'A7'], partial: ['Stations', 'C5'], retained: selected, home: selected };
  for (const [kind, expected] of Object.entries(cases)) {
    const output = 'View ' + kind + '.xlsx';
    if (kind === 'home') { scope = home; await reload() }
    const id = await openResource();
    const path = join(project, output);
    const root = prefix + ':document-sheet:' + id;
    const dest = pathKey(scope.workspace, path);
    const foreign = pathKey(other, path);
    await position(kind + '-original', original);
    assert.deepEqual(await read(dest), {});
    if (kind === 'preferred') await select('Readings', 'A4');
    await select(...selected);
    assert.deepEqual(await position(kind + '-selected', selected, kind === 'first'), selected);
    const before = await read(root);
    const b3 = JSON.parse(before[root + child(3)]);
    assert.equal(b3.active, 'B3');
    assert.equal(before[root], '2');
    const gridAt = cell => JSON.stringify({ ...b3, active: cell, origin: cell, extent: cell });
    const protectedKeys = { [foreign]: '1', [foreign + child(2)]: gridAt('D5') };
    await seed(protectedKeys);
    if (kind === 'preferred') await seed({ [dest]: '1', [dest + child(2)]: gridAt('A7') });
    if (kind === 'partial') await seed({ [dest + child(3)]: gridAt('C5') });
    if (kind === 'home') {
      const tab = (await list()).find(tab => tab.resource === id);
      assert.equal(tab.workspaceId, workspace.id);
      assert.equal(tab.homeWorkspaceId, workspace.id);
      assert.equal(tab.sessionId, undefined);
    }
    await save(output, id);
    if (kind === 'continued') {
      await select(...expected);
      await position('continued-next', expected, true);
    }
    result[kind] = { before, saved: await read(dest), attachment: await read(root) };
    assert.deepEqual(result[kind].attachment, {});
    for (const key of Object.keys(before)) assert.ok(dest + key.slice(root.length) in result[kind].saved, key);
    if (kind === 'retained') {
      // Recreate an earlier saved tab whose view was only recorded under its document ID.
      await pane('sessions');
      await selectChat(secondChat.id);
      await until(() => evaluate('!' + ui(active)), 'leave saved tab mounted in the first session only');
      await evaluate('Object.keys(' + JSON.stringify(await read(dest)) + ').forEach(k => localStorage.removeItem(k))');
      await seed(before);
      assert.deepEqual(await read(dest), {});
      await reload();
      assert.equal(await ready(output), id);
      await position('retained-tab', expected, true);
    }
    await close();
    if (kind === 'first') {
      assert.notEqual(await openResource(), id);
      await position('reopened-attachment', original, true);
      await close();
    }
    await pane('files');
    await hit('open file tree copy', '.file-row[aria-label=' + JSON.stringify(output) + ']');
    const local = await ready(output);
    assert.notEqual(local, id);
    assert.equal((await status(local)).path, path);
    await position(kind + '-file', expected, true);
    assert.deepEqual(await read(foreign), protectedKeys);
    assert.equal(hash(readFileSync(path)), result.source);
    await close();
    report();
  }
  // Reject only these view preferences while the actual file and editor
  // record are being saved. Leave the renderer and file service unchanged.
  scope = session;
  await reload();
  const output = 'View quota.xlsx';
  const id = await openResource();
  await select(...selected);
  const root = prefix + ':document-sheet:' + id;
  const dest = pathKey(scope.workspace, join(project, output));
  const before = await read(root);
  await evaluate('(() => { const target = ' + JSON.stringify(dest) + ';' +
    'const original = Storage.prototype.setItem, rejected = new Set();' +
    'Storage.prototype.setItem = function(key, value) {' +
    'const kind = key === target || key.startsWith(target + ":") ? "sheet" : key.endsWith(":window-content") ? "window" : "";' +
    'if (kind && !rejected.has(kind)) { rejected.add(kind); throw new DOMException("test quota","QuotaExceededError") }' +
    'return original.call(this, key, value) };' +
    'window.restoreQuotaProbe = () => { Storage.prototype.setItem = original; delete window.restoreQuotaProbe; return [...rejected].sort() };' +
    'return true })()');
  try { await save(output, id) }
  finally { result.rejected = await evaluate('window.restoreQuotaProbe()'); report() }
  assert.deepEqual(result.rejected, ['sheet', 'window']);
  await position('saved-after-quota', selected);
  result.quota = { before, saved: await read(dest), attachment: await read(root) };
  report();
  await reload();
  assert.equal(await ready(output), id);
  await position('retry-after-quota', selected, true);
  assert.deepEqual(await read(root), {});
  assert.equal((await status(id)).path, join(project, output));
  await close();
  report();
  assert.deepEqual(readFileSync(join(project, fixture)), source);
  assert.deepEqual(result.cases.map(({ label, actual }) => [label, ...actual]),
    result.cases.map(({ label, expected }) => [label, ...expected]));
}
