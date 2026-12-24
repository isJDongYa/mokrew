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
import { createHash } from 'node:crypto';
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { fileAssociations } from './file-associations.mjs';

const tree = resolve(process.argv[2] ?? 'dist/tree');
const manifest = JSON.parse(readFileSync(join(tree, 'tree-lock.json')));
const formats = manifest.selection.formats;
for (const format of ['docx', 'xlsx', 'pptx']) {
  const name = '@mokrew/' + format + '-shared';
  assert.equal(Boolean(manifest.packages[name]), formats.includes(format), name);
  assert.equal(existsSync(join(tree, 'node_modules', name)), formats.includes(format), name);
  assert.equal(manifest.components.some(part => part.package === name), false, name);
}
if (manifest.selection.browser) {
  const { documentExtensions } = await import('@mokrew/contracts/file-format');
  const page = readFileSync(join(tree, 'node_modules/@mokrew/growth.web/assets/index.html'), 'utf8');
  const panels = readFileSync(join(tree, 'node_modules/@mokrew/growth.web/assets/panels.css'), 'utf8');
  assert.equal(panels.includes('.document-find '), formats.length > 0);
  for (const selector of ['.office-pane-grip {', '.pdf-scan-preview > footer', '.word-comment-card {']) {
    assert.equal(panels.includes(selector), formats.length > 0, selector);
  }
  for (const [format, selectors] of Object.entries({
    docx: ['.word-zoom-slider', '.word-paragraph-settings fieldset', '--word-paper-ink:'],
    xlsx: ['.worksheet-paste-special', '.worksheet-filter-dialog', '--sheet-surface:'],
    pptx: ['.office-slide-sorter-card', '.office-slide-chart-filter-preview', '--slide-page-edge:'],
    pdf: ['.pdf-object-panel', '.pdf-navigation-grip', '--pdf-page-surface:'],
  })) {
    for (const selector of selectors) assert.equal(panels.includes(selector), formats.includes(format), selector);
  }
  const map = JSON.parse(page.match(/<script type="importmap">([\s\S]*?)<\/script>/u)[1]);
  const imports = {};
  for (const name of Object.keys(manifest.packages)) {
    if (manifest.components.some(part => part.package === name)) continue;
    const pkg = JSON.parse(readFileSync(join(tree, 'node_modules', name, 'package.json'), 'utf8'));
    for (const [key, entry] of Object.entries(pkg.exports ?? {})) {
      const path = entry.default.slice(2);
      if (manifest.browser.includes('node_modules/' + name + '/' + path)) {
        imports[name + key.slice(1)] = '/_pkg/' + name.slice('@mokrew/'.length) + '/' + path;
      }
    }
  }
  assert.deepEqual(map, { imports });
  for (const format of ['docx', 'xlsx', 'pptx']) {
    assert.equal(Object.keys(imports).some(key => key.startsWith('@mokrew/' + format + '-shared/')), formats.includes(format), format);
  }
  const editors = JSON.parse(page.match(/data-document-editors='([^']+)'/u)[1]);
  assert.deepEqual(editors, Object.fromEntries(formats.map(format => [format, documentExtensions[format]])));
  assert.ok(!manifest.packages['@mokrew/growth.web'].files.some(file =>
    /^dist\/ui\/(?:word-|office-(?:word|pdf|slides|sheet)|pdf-|pptx-|sheet-|slide-|document-)/u.test(file)), 'private editor leaked into host');
}
const workspaceUI = manifest.selection.browser && formats.length > 0;
for (const file of ['index.js', 'document-view.js', 'document-interface.js', 'office-review-dialog.js']) {
  const path = 'node_modules/@mokrew/growth.documents/dist/ui/' + file;
  assert.equal(manifest.browser.includes(path), workspaceUI, path);
  assert.equal(existsSync(join(tree, path)), workspaceUI, path);
  assert.equal(existsSync(join(tree, 'node_modules/@mokrew/growth.web/dist/ui', file)), false, file);
}
const scratch = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-installation-')));
const project = join(scratch, 'workspace');
mkdirSync(project);
process.env.MOKREW_DEFAULT_WORKSPACE_DIR = project;
process.env.MOKREW_DATA_DIR = join(scratch, 'data');
const report = { tree: basename(tree), evidence: readFileSync(join(tree, 'tree-lock.sha256'), 'utf8').trim(),
  selection: manifest.selection, modules: manifest.browser.length, files: {} };
const delivered = Object.entries(manifest.packages);
const installed = name => existsSync(join(tree, 'node_modules', name));
assert.equal(installed('pdfjs-dist'), false);
report.pdfCodec = installed('@mokrew/growth.document.pdf/assets/codecs/mokrew-pdf.wasm');
assert.equal(report.pdfCodec, formats.includes('pdf'));
if (process.platform === 'darwin') {
  const native = { 'word-grammar': 'docx', 'print-slides-macos': 'pptx' };
  report.helpers = [];
  for (const [helper, format] of Object.entries(native)) {
    const present = installed('@mokrew/growth.desktop/dist/' + helper);
    assert.equal(present, manifest.selection.browser && formats.includes(format), helper);
    if (present) report.helpers.push(helper);
  }
  if (manifest.selection.browser && basename(tree) === 'app') {
    const plist = resolve(tree, '../../Info.plist');
    const declared = JSON.parse(execFileSync('/usr/bin/plutil',
      ['-extract', 'CFBundleDocumentTypes', 'json', '-o', '-', plist]));
    assert.deepEqual(declared, fileAssociations(manifest.selection).macDocumentTypes);
    report.associations = declared;
  }
}
for (const [name, part] of delivered) {
  const pkg = JSON.parse(readFileSync(join(tree, 'node_modules', name, 'package.json')));
  for (const key of ['scripts', 'devDependencies', 'files']) assert.equal(Object.hasOwn(pkg, key), false, name + ':' + key);
  for (const [key, value] of Object.entries(pkg.exports)) {
    assert.deepEqual(Object.keys(value), ['default']);
    assert.ok(part.files.includes(value.default.slice(2)), name + ':' + key);
    assert.notEqual(key, './document-commands');
    assert.notEqual(key, './kit');
  }
  assert.equal(part.files.some(file => file.endsWith('.js.map') || file === 'dist/document-commands.js'), false, name);
  if (!manifest.selection.browser) assert.equal(part.files.some(file => file.startsWith('dist/ui/')), false, name);
}
report.packages = delivered.length;
report.runtimeScripts = delivered.reduce((n,[,part]) => n + part.files.filter(f => f.endsWith('.js')).length, 0);
const version = execFileSync(process.execPath, [join(tree, 'cli.js'), 'version', '--json'], { encoding: 'utf8' });
assert.ok(version.includes(manifest.version));
if (!manifest.selection.browser) {
  assert.deepEqual(manifest.browser, []);
  for (const name of ['desktop.js', 'node_modules/@mokrew/growth.web', 'node_modules/@mokrew/growth.desktop',
    'node_modules/@mokrew/growth.document.docx/dist/borders',
    'node_modules/@mokrew/growth.document.docx/assets/ooxml-art-borders/OfficeOpenXML-WordprocessingMLArtBorders.zip']) {
    assert.equal(existsSync(join(tree, name)), false, name);
  }
}
const { RunningTree } = await import(pathToFileURL(join(tree, 'node_modules/@mokrew/tree/dist/startup.js')));
const app = new RunningTree(process.env.MOKREW_DATA_DIR);
const toolkit = app.tools;
const catalogue = () => toolkit.available().filter(item => item.name.startsWith('document_'));
try {
  await app.prepare();
  assert.equal(catalogue().length, formats.length ? 6 : 0);
  const facts = app.tree.seed.facts();
  const fileOps = consumer => facts.find(link => link.consumer === consumer && link.trait === 'sand.file')?.authority.operations;
  const owner = fileOps('mokrew.documents');
  const storage = fileOps('mokrew.documents/storage');
  assert.ok(owner && storage);
  for (const op of ['atomicWrite', 'atomicWriteNew', 'renameSync']) {
    assert.ok(!owner.includes(op));
    assert.ok(storage.includes(op));
  }
  assert.deepEqual(facts.filter(f => f.provider === 'mokrew.documents/storage').map(f => f.consumer), ['mokrew.documents']);
  assert.throws(() => app.tree.startById('mokrew.documents/storage'));
  assert.ok(!app.tree.instances().some(i => i.id === 'mokrew.documents/storage'));
  report.storage = { owner, storage };
  const tools = facts.filter(fact => fact.provider === 'mokrew.documents/tools');
  assert.equal(tools.length, formats.length ? 1 : 0);
  if (formats.length) {
    const fields = catalogue().find(item => item.name === 'document_read').parameters.properties;
    for (const format of ['docx','xlsx','pptx','pdf']) {
      const key = format === 'docx' ? 'word' : format;
      assert.equal(Object.hasOwn(fields, key), formats.includes(format));
    }
    assert.deepEqual(tools[0].authority.operations, ['install']);
    assert.deepEqual(app.tree.seed.facts().find(f => f.consumer === 'mokrew.documents/tools').authority.operations, ['publish']);
    assert.throws(() => app.tree.startById('mokrew.documents/tools'));
    assert.ok(!app.tree.instances().some(i => i.id === 'mokrew.documents/tools'));
    assert.deepEqual(catalogue().filter(t => t.name === 'document_read').map(t => t.name), ['document_read']);
    const goal = toolkit.available('read-only', { goalChecker: true });
    assert.ok(goal.some(t => t.name === 'document_read'));
    assert.ok(!goal.some(t => t.name === 'document_edit'));
  }
  const workspace = (await app.dispatch('workspace.add', { path: project })).id;
  const tool = async (name, input) => {
    let result = await app.dispatch('tool.invoke', { name, input, workspace });
    if (result.detailResource) result = JSON.parse(app.resources.bytes(result.detailResource).toString('utf8'));
    assert.equal(result.ok, true, name + ' ' + result.text);
    return result.value;
  };
  const skill = (await app.dispatch('skill.list')).find(item => item.id === 'document');
  assert.equal(!!skill, !!formats.length);
  for (const format of ['docx', 'xlsx', 'pptx', 'pdf']) {
    const selected = formats.includes(format);
    assert.equal(existsSync(join(tree, 'node_modules/@mokrew/growth.document.' + format)), selected);
    const client = 'node_modules/@mokrew/growth.document.' + format + '/dist/ui/index.js';
    const withView = selected && manifest.selection.browser;
    assert.equal(existsSync(join(tree, client)), withView);
    assert.equal(manifest.browser.includes(client), withView);
    assert.equal(app.browserMaterial(client), undefined);
    assert.equal(existsSync(join(tree, 'node_modules/@mokrew/growth.skills/skills/document', format, 'guide.md')), selected);
  }
  assert.equal(app.tree.instances().filter(i => i.id.startsWith('mokrew.document.')).length, 0);
  const sha = path => createHash('sha256').update(readFileSync(path)).digest('hex');
  for (const format of formats) {
    const path = join(project, 'installation.' + format);
    const text = format === 'pdf' ? '421.05' : 'active-' + format + '-421';
    if (format === 'pdf') {
      const fixtures = process.env.MOKREW_TEST1_DIR || process.env.MOKREW_TEST_FIXTURES;
      if (!fixtures) {
        report.pdfEditing = 'No PDF samples configured';
        continue;
      }
      const { pdfCoreTablesFixtures: [ledger] } = await import('./check-pdf-core-fields-desktop.mjs');
      copyFileSync(join(fixtures, '__echoink_document_fixtures__', 'pdf', ledger), path);
    } else {
      await tool('document_create', { path });
    }
    const original = sha(path);
    const { id } = await tool('document_open', { path });
    const initial = await tool('document_read', { id });
    const sheet = initial.content.xlsx?.items[0]?.id;
    const mode = await app.dispatch('document.mode', { workspace, id, edit: true });
    const query = format === 'pdf' ? { pdf: { scope: 'tables', page: 1, tableColumn: 3 } }
      : sheet ? { xlsx: { scope: 'cell', sheetId: sheet, cell: 'A1' } } : {};
    const read = args => tool('document_read', { ...args, ...query });
    const changed = content => format === 'pdf'
      ? content.items.some(cell => cell.text === text) && !content.items.some(cell => cell.text === '(42.50)')
      : JSON.stringify(content).includes(text);
    if (format === 'pdf') {
      const { content } = await read({ id });
      const cell = content.items.find(item => item.text === '(42.50)');
      assert.ok(cell, 'Expected the original amount in the installed PDF engine');
      const edit = { operation: 'replaceTableCellText', pageNumber: 1, documentId: content.documentId,
        revision: content.revision, tableId: cell.table, tableRow: cell.rowIndex, tableColumn: cell.columnIndex,
        text, confirmInferred: true };
      await tool('document_edit', { id, revision: mode.revision, edit });
    } else {
      const command = {
        docx: { kind: 'word.insertParagraph', text },
        xlsx: { kind: 'sheet.setCell', sheet, cell: 'A1', value: text },
        pptx: { kind: 'presentation.addSlide', name: text },
      }[format];
      await tool('document_edit', { id, revision: mode.revision, command });
    }
    const live = await read({ id });
    assert.ok(changed(live.content));
    assert.equal(sha(path), original);
    assert.ok(!changed((await read({ path })).content));
    let revision = live.document.revision;
    for (const direction of ['undo', 'redo']) {
      await app.dispatch('document.command', { id, workspace, revision, direction });
      const state = await read({ id });
      assert.equal(changed(state.content), direction === 'redo');
      revision = state.document.revision;
    }
    await tool('document_save', { id, revision });
    assert.notEqual(sha(path), original);
    await app.dispatch('document.discard', { workspace, id });
    const reopened = await tool('document_open', { path });
    assert.ok(changed((await read({ id: reopened.id })).content));
    report.files[format] = { original, saved: sha(path), revision, reopened: reopened.id };
    if (process.env.MOKREW_CHECKLIST_SAVED) {
      copyFileSync(path, join(process.env.MOKREW_CHECKLIST_SAVED, basename(path)));
    }
  }
  report.activated = app.tree.instances().filter(item => item.id.startsWith('mokrew.document.')).map(item => item.id);
  assert.deepEqual(report.activated.toSorted(), Object.keys(report.files).map(format => 'mokrew.document.' + format).sort());
} finally { await app.close(); rmSync(scratch, { recursive: true, force: true }) }
// A retired catalogue cannot prepare work. Do not query unrelated, already-closed environment probes.
await assert.rejects(toolkit.prepare('document_read', {}, { session: { id: 'workbench' },
  signal: new AbortController().signal }), /当前会话的工具不可用/);
console.log(JSON.stringify(report, null, 2));
