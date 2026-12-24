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
import { execFileSync } from 'node:child_process';
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

const desktop = process.argv.includes('--desktop');
const drive = desktop && (await import('./check-growth-desktop.mjs')).runGrowthDesktop;
const tree = resolve(process.argv[2] || 'dist/tree-none');
const lock = readFileSync(join(tree, 'tree-lock.json'));
const originalFormats = JSON.parse(lock.toString()).selection.formats;
assert.equal(existsSync(join(tree, 'node_modules/@mokrew/growth.document.xlsx')), false);
const { Host } = await import(pathToFileURL(join(tree, 'node_modules/@mokrew/tree/dist/transport.js')));
const root = mkdtempSync(join(tmpdir(), 'mokrew-xlsx-install-'));
const project = join(root, 'workspace');
const path = join(root, 'xlsx.growth');
const directory = join(root, 'profile');
let host;
try {
  mkdirSync(project);
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = project;
  const archive = process.argv.find(arg => arg.startsWith('--archive='))?.slice('--archive='.length);
  if (archive) copyFileSync(archive, path);
  else execFileSync(process.execPath, ['scripts/growth.mjs', 'pack', 'packages/growth.document.xlsx', path], { stdio: 'inherit' });
  host = await Host.open(directory, { port: 0 });
  const call = (action, args) => host.runtime.dispatch(action, args);
  const page = async resource => {
    const response = await fetch(new URL(resource, host.address.url));
    assert.equal(response.status, 200, resource);
    return response.text();
  };
  const info = await call('growth.inspect', { path });
  assert.equal(info.id, 'mokrew.document.xlsx');
  await assert.rejects(call('growth.install', { path, evidence: info.evidence }), /授/);
  if (desktop) {
    const { inbox } = await call('growth.list');
    mkdirSync(inbox, { recursive: true });
    copyFileSync(path, join(inbox, 'xlsx.growth'));
    await drive(host, root, 'install-xlsx');
  } else await call('growth.install', { path, evidence: info.evidence, trust: true });
  const report = await call('growth.list');
  assert.equal(report.restart, true);
  assert.doesNotMatch(await page('/'), /\.xlsx"/u);
  await host.close();
  host = await Host.open(directory, { port: 0 });
  const workspace = (await call('workspace.add', { path: project })).id;
  assert.match(await page('/'), /"xlsx":\["\.xlsx"/u);
  assert.match(await page('/panels.css'), /\.worksheet-filter-dialog/u);
  assert.match(await page('/_ui/document-xlsx/index.js'), /createWorkbookSurface/u);
  if (!originalFormats.length) assert.match(await page('/_ui/document-xlsx/workspace.js'), /createDocumentView/u);
  const skill = await call('skill.show', { id: 'document' });
  assert.match(skill.body, /xlsx\/guide\.md/u);
  for (const format of originalFormats) assert.ok(skill.body.includes(format + '/guide.md'), format + ' guide must remain available');
  const tool = async (name, input) => {
    let result = await call('tool.invoke', { name, input, workspace });
    if (result.detailResource) result = JSON.parse(host.runtime.resources.bytes(result.detailResource).toString('utf8'));
    assert.equal(result.ok, true, name + ' ' + result.text);
    return result.value;
  };
  const file = join(project, 'standalone.xlsx');
  await tool('document_create', { path: file });
  const { id } = await tool('document_open', { path: file });
  const sheet = (await tool('document_read', { id })).content.xlsx.items[0].id;
  const mode = await call('document.mode', { workspace, id, edit: true });
  const text = 'standalone-xlsx-421';
  await tool('document_edit', { id, revision: mode.revision, command: { kind: 'sheet.setCell', sheet, cell: 'A1', value: text } });
  const read = id => tool('document_read', { id, xlsx: { scope: 'cell', sheetId: sheet, cell: 'A1' } });
  await tool('document_save', { id, revision: (await read(id)).document.revision });
  await call('document.discard', { workspace, id });
  const reopened = await tool('document_open', { path: file });
  assert.ok(JSON.stringify((await read(reopened.id)).content).includes(text));
  await call('document.discard', { workspace, id: reopened.id });
  if (desktop) await drive(host, root, 'open-xlsx');
  assert.equal((await call('growth.disable', { evidence: info.evidence })).restart, true);
  await host.close();
  host = await Host.open(directory, { port: 0 });
  await call('growth.uninstall', { evidence: info.evidence });
  assert.doesNotMatch(await page('/'), /\.xlsx"/u);
  if (originalFormats.length) {
    const restored = await call('skill.show', { id: 'document' });
    assert.doesNotMatch(restored.body, /xlsx\/guide\.md/u);
    for (const format of originalFormats) assert.ok(restored.body.includes(format + '/guide.md'));
  }
  assert.deepEqual(readFileSync(join(tree, 'tree-lock.json')), lock);
  console.log('Verified external XLSX installation, UI, skill, edit, save, reopen and removal.');
} finally {
  await host?.close();
  rmSync(root, { recursive: true, force: true });
}
