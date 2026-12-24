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
import { buildId, installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { channel } from 'node:diagnostics_channel';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, renameSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
const { RunningTree } = await installed('tree/dist/startup.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { readWordDatabaseInstruction } = await installed('growth.document.docx/dist/engine/docxRuntime/wordDatabaseFields.js');
const { readWordLinkedField } = await installed('growth.document.docx/dist/engine/docxRuntime/wordLinkedFields.js');
import { databaseFixtures, expectedRows } from '../docx-database-cases.mjs';
import { clearance, externalContents, linkedFieldFixtures } from '../docx-linked-field-cases.mjs';

const fixtures = join(resolve(process.argv[2] ?? process.env.MOKREW_TEST1_DIR), '__echoink_document_fixtures__', 'docx');
const out = resolve(process.argv[3] ?? 'dist/test-results/docx-local-field-snapshots');
mkdirSync(out, { recursive: true });
const base = realpathSync(mkdtempSync(join(out, 'local-')));
const project = join(base, 'project');
mkdirSync(project);
const build = () => buildId();
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const report = { build: build(), sources: {}, selections: [], writes: [], rejected: [] };
const [master, appendix, picture] = linkedFieldFixtures;
const [database, csv] = databaseFixtures;
const path = name => join(project, name);
const src = name => readFileSync(path(name));
const original = name => readFileSync(join(fixtures, name));
for (const name of [...linkedFieldFixtures, ...databaseFixtures]) {
  copyFileSync(join(fixtures, name), path(name));
  report.sources[name] = hash(src(name));
}
assert.ok(report.sources[master].startsWith('a41e96ae161d'));
assert.ok(report.sources[database].startsWith('34c29098396e'));
const main = 'word/document.xml';
const modify = (bytes, fn) => {
  const parts = unzipSync(bytes), input = strFromU8(parts[main]);
  const changed = fn(input);
  assert.notEqual(changed, input);
  return Buffer.from(zipSync({ ...parts, [main]: strToU8(changed) }));
};
const changed = modify(src(appendix), xml => xml.replace('South gangway', 'North ramp')
  .replace('07:15', '09:35').replace('Harbour access checklist', 'Visitor intake')
  .replace('Valve inspection checkpoints', 'Ramp access').replace('w:start="41"', 'w:start="55"'));
const clock = { now: () => new Date('2026-12-16T05:00:00.000Z') };
const session = (name, bytes = src(name)) => open(path(name), bytes, { clock });
const stage = channel('mokrew.docx.engine');
const previous = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(base, 'home');
const tree = new RunningTree(join(base, 'runtime'));
const field = (s, mode) => mode === 'database' ? s.ast().word.databaseFields[0]
  : s.ast().word.fields.find(f => f.instruction.startsWith(mode + ' '));
const stamp = (s, mode) => s.read({ scope: 'fields', id: field(s, mode).id }).word.field.cache;
const point = (s, mode, source) => ({
  kind: mode === 'database' ? 'word.refreshDatabaseField' : mode === 'RD' ? 'word.refreshReferencedContents' : 'word.refreshLinkedField',
  fieldId: field(s, mode).id, expectedInstruction: field(s, mode).instruction, ...source,
});
const batch = commands => ({ kind: 'document.batch', commands });
const saveReport = () => writeFileSync(join(out, 'links.json'), JSON.stringify(report, null, 2) + '\n');

function refuse(s, id, label, command, reason) {
  const ast = s.ast(), bytes = s.save(), state = s.state();
  assert.throws(() => s.apply(command), reason);
  assert.equal(s.ast(), ast);
  assert.deepEqual(s.state(), state);
  assert.deepEqual(s.save(), bytes);
  report.rejected.push({ id, label, unchanged: hash(bytes) });
}

async function write(s, id, name, label, command, verify, expected = [main]) {
  const input = s.save(), before = s.ast(), receipt = s.apply(command);
  assert.equal(receipt.changed, true);
  const values = verify(s), after = s.ast();
  assert.ok(s.undo());
  assert.equal(s.ast(), before);
  assert.deepEqual(s.save(), input);
  assert.ok(s.redo());
  assert.equal(s.ast(), after);
  assert.deepEqual(verify(s), values);
  const bytes = s.save(), a = unzipSync(input), b = unzipSync(bytes);
  const parts = [...new Set([...Object.keys(a), ...Object.keys(b)])]
    .filter(p => !a[p] || !b[p] || hash(a[p]) !== hash(b[p])).sort();
  assert.deepEqual(parts, [...expected].sort());
  const file = join(out, label + '.docx');
  writeFileSync(file, bytes);
  s.close();
  const log = [];
  const probe = event => log.push(event.stage);
  stage.subscribe(probe);
  try {
    const cold = session(name, readFileSync(file));
    assert.deepEqual(verify(cold), values);
    assert.deepEqual(cold.save(), bytes);
    assert.equal(log.includes('external-source-start'), false);
    assert.deepEqual((await cold.validateSchema()).issues, []);
    report.writes.push({ id, label, parts, sha256: hash(bytes), values, undo: true, redo: true, cold: true, schema: 'pass' });
    saveReport();
    console.log(label, 'OK');
    return cold;
  } finally { stage.unsubscribe(probe) }
}

try {
  const { id: workspace } = await tree.dispatch('workspace.add', { name: 'Local fields', path: project });
  const inspect = (file, scope = workspace, workspaceOnly = false) => tree.dispatch('tool.invoke', {
    name: 'file_inspect', input: { path: file, sha256: true, workspaceOnly }, workspace: scope,
  });
  async function choose(name) {
    const file = path(name);
    const probe = await inspect(file);
    assert.equal(probe.ok, true);
    const asset = await tree.dispatch('resource.import', { workspace, path: file });
    const bytes = tree.resources.bytes(asset.id, { workspaceId: workspace });
    assert.equal(probe.value.sha256, asset.file);
    assert.equal(hash(bytes), asset.file);
    assert.equal(hash(src(name)), asset.file);
    report.selections.push({ name, sha256: asset.file });
    return { sourceName: name, sourceSha256: asset.file, base64: bytes.toString('base64') };
  }
  // No path is opened by the field evaluator. Exercise both the actual
  // workspace gate and the explicit local resource snapshots used by Office.
  for (const name of [appendix, csv]) {
    const outside = join(base, name);
    copyFileSync(path(name), outside);
    await assert.rejects(inspect(outside, workspace, true), /工作区/u);
    await assert.rejects(inspect(path(name), 'removed-workspace'), /工作区/u);
  }
  report.scopeChecks = { outsideAutomaticPreviewDenied: 2, invalidWorkspaceDenied: 2 };
  const remote = ['//share.invalid/reports/', 'file://share.invalid/reports/', 'https://share.invalid/',
    '\\\\share.invalid\\reports\\', '\\\\\\\\share.invalid\\\\reports\\\\'];
  for (const target of remote) {
    assert.equal(readWordLinkedField('INCLUDETEXT "' + target + appendix + '"'), undefined);
    assert.equal(readWordDatabaseInstruction('DATABASE \\d "' + target + csv + '" \\s "SELECT * FROM [' + csv + ']"'), undefined);
  }
  for (const local of ['file:///local/', 'C:/local/', 'subfolder/']) {
    assert.equal(readWordLinkedField('INCLUDETEXT "' + local + appendix + '"').name, appendix);
    assert.equal(readWordDatabaseInstruction('DATABASE \\d "' + local + csv + '" \\s "SELECT * FROM [' + csv + ']"').name, csv);
  }
  report.sourceKinds = { refusedPrefixes: remote.length, localPrefixes: 3 };
  const src1 = await choose(appendix), pic = await choose(picture);
  let s = session(master);
  const oldLink = point(s, 'LINK', src1);
  refuse(s, 'WC-168', 'no-file', { ...oldLink, base64: undefined }, /file data/u);
  s = await write(s, 'WC-168', master, 'picture', point(s, 'INCLUDEPICTURE', pic), current => {
    const image = current.ast().word.blocks.find(b => b.id === field(current, 'INCLUDEPICTURE').paragraphId).runs[0].image;
    assert.equal(hash(current.readPart(image.resourceId)), pic.sourceSha256);
    return { part: image.resourceId, digest: stamp(current, 'INCLUDEPICTURE').sha256 };
  }, ['[Content_Types].xml', main, 'word/_rels/document.xml.rels', 'word/media/' + picture]);
  s = await write(s, 'WC-168', master, 'old-link', oldLink, current => {
    assert.equal(field(current, 'LINK').result, clearance);
    assert.equal(stamp(current, 'LINK').sha256, src1.sourceSha256);
    return stamp(current, 'LINK');
  });
  const newer = 'new-appendix.docx';
  const link = field(s, 'LINK');
  s = await write(s, 'WC-168', master, 'redirect', {
    kind: 'word.updateField', fieldId: link.id, instruction: link.instruction.replace(appendix, newer),
  }, current => {
    assert.equal(field(current, 'LINK').linked.name, newer);
    assert.equal(field(current, 'LINK').result, clearance);
    assert.deepEqual(stamp(current, 'LINK'), { source: 'not-checked', lastRefresh: 'unknown' });
    return stamp(current, 'LINK');
  });
  // The selected name remains fixed while the file changes between
  // inspection and import. Reject the new bytes under the old digest.
  writeFileSync(path(newer), src(appendix));
  const originalProbe = await inspect(path(newer));
  writeFileSync(path(newer), changed);
  const replacement = await tree.dispatch('resource.import', { workspace, path: path(newer) });
  assert.notEqual(originalProbe.value.sha256, replacement.file);
  const picked = { sourceName: newer, sourceSha256: originalProbe.value.sha256,
    base64: tree.resources.bytes(replacement.id, { workspaceId: workspace }).toString('base64') };
  refuse(s, 'WC-168', 'changed-between-inspect-and-import', point(s, 'LINK', picked), /源文件版本/u);
  report.replaced = { inspected: picked.sourceSha256, imported: replacement.file };
  const src2 = await choose(newer);
  const relink = point(s, 'LINK', src2);
  refuse(s, 'WC-168', 'previous-file', oldLink, /file named/u);
  refuse(s, 'WC-168', 'stale-selection', { ...relink, expectedInstruction: oldLink.expectedInstruction }, /域的来源/u);
  refuse(s, 'WC-168', 'stale-bytes', { ...relink, base64: src1.base64 }, /源文件版本/u);
  s = await write(s, 'WC-168', master, 'redirect-updated', relink, current => {
    assert.equal(field(current, 'LINK').result, 'North ramp opens at 09:35.');
    assert.equal(stamp(current, 'LINK').sha256, src2.sourceSha256);
    assert.equal(stamp(current, 'INCLUDEPICTURE').sha256, pic.sourceSha256);
    return stamp(current, 'LINK');
  });
  s.close();

  const csv1 = await choose(csv);
  const records = current => current.ast().word.blocks.find(b => b.type === 'table').rows
    .map(row => row.cells.map(c => c.blocks.map(b => b.text).join('')));
  s = session(database);
  const first = point(s, 'database', csv1);
  refuse(s, 'WC-166', 'no-file', { ...first, base64: undefined }, /source|file|data/iu);
  refuse(s, 'WC-166', 'wrong-table', { ...first, sourceName: 'another.csv' }, /source named/u);
  s = await write(s, 'WC-166', database, 'database-first', first, current => {
    assert.equal(stamp(current, 'database').sha256, csv1.sourceSha256);
    assert.deepEqual(records(current), expectedRows);
    return { stamp: stamp(current, 'database'), records: records(current) };
  });
  const reordered = ['Comments,Review status,Pressure bar,Test Unit', 'Ignored,Pending,29.5,Valve A',
    'First,Accepted,22.5,Valve C', '"Second, checked",Accepted,12,Valve B',
    'Third,Accepted,9,Valve Z', 'Fourth,Accepted,5,Valve D'].join('\r\n');
  writeFileSync(path(csv), reordered.replace('Pressure bar', 'Reading'));
  const badHeader = await choose(csv);
  refuse(s, 'WC-166', 'missing-column', point(s, 'database', badHeader), /unknown column/u);
  writeFileSync(path(csv), reordered);
  const csv2 = await choose(csv);
  const second = point(s, 'database', csv2);
  refuse(s, 'WC-166', 'old-version', { ...second, base64: csv1.base64 }, /源文件版本/u);
  refuse(s, 'WC-166', 'old-query', { ...second, expectedInstruction: first.expectedInstruction + ' ' }, /域的来源/u);
  s = await write(s, 'WC-166', database, 'database-new', second, current => {
    assert.deepEqual(records(current), [expectedRows[0], ['Valve B', '12', 'Second, checked'], ['Valve Z', '9', 'Third']]);
    assert.equal(field(current, 'database').instruction, first.expectedInstruction);
    assert.equal(stamp(current, 'database').sha256, csv2.sourceSha256);
    return { stamp: stamp(current, 'database'), records: records(current) };
  });
  for (const encoding of ['utf-16le', 'utf-16be']) {
    const bytes = Buffer.from('\uFEFF' + reordered.replace('Third,Accepted', '复查,Accepted'), 'utf16le');
    writeFileSync(path(csv), encoding === 'utf-16le' ? bytes : bytes.swap16());
    const data = await choose(csv);
    s = await write(s, 'WC-166', database, 'database-' + encoding, point(s, 'database', data), current => {
      const cache = stamp(current, 'database');
      assert.equal(cache.sha256, data.sourceSha256);
      assert.equal(cache.encoding, encoding);
      assert.deepEqual(records(current).at(-1), ['Valve Z', '9', '复查']);
      return { stamp: cache, records: records(current) };
    });
  }
  renameSync(path(csv), path(csv + '.offline'));
  await assert.rejects(choose(csv));
  refuse(s, 'WC-166', 'offline', { ...second, base64: '' }, /source|file|data|empty/iu);
  s.close();

  const multi = modify(src(master), xml => {
    const toc = xml.match(/<w:p>.*?<\/w:p>/gu).slice(10).join('');
    assert.ok(toc.includes('TOC'));
    return xml.replace(toc, toc + toc.replace('1-2', '1-1'));
  });
  writeFileSync(join(out, 'two-tables.docx'), multi);
  s = session(master, multi);
  const unrelated = current => current.ast().word.fields.filter(f => f.linked && f.linked.mode !== 'reference')
    .map(f => [f.instruction, f.result]);
  const previousFields = unrelated(s);
  const labels = (word, start) => ({ paragraphs: Object.fromEntries(word.blocks.filter(b => b.outlineLevel >= 0)
    .map((b, index) => [b.id, { label: String(start + index) }])) });
  const plan = (current, source, firstPage) => {
    const request = point(current, 'RD', source);
    const before = current.ast(), state = current.state();
    const preview = current.previewReferencedWord(request).word;
    assert.equal(preview.pageLayout.pageNumberStart, firstPage);
    assert.equal(current.ast(), before);
    assert.deepEqual(current.state(), state);
    const tables = before.word.contentsTables;
    assert.equal(tables.length, 2);
    return tables.map(table => ({ ...request, tableId: table.id, pagination: labels(before.word, 1),
      referencePagination: labels(preview, firstPage) }));
  };
  function contents(source, rows) {
    return current => {
      const word = current.ast().word;
      assert.equal(field(current, 'RD').result, '');
      assert.deepEqual(unrelated(current), previousFields);
      assert.equal(stamp(current, 'RD').sha256, source.sourceSha256);
      const actual = word.contentsTables.map(table => table.paragraphIds
        .map(id => word.blocks.find(b => b.id === id).text).filter(Boolean));
      const local = ['Route diagram\t1', 'Existing author notes\t2'];
      assert.deepEqual(actual, [[...local, ...rows], [...local, rows[0]]]);
      return { actual, stamp: stamp(current, 'RD') };
    };
  }
  const plans = plan(s, src1, 41);
  refuse(s, 'WC-118', 'missing-source-pages', { ...plans[0], scope: 'pages', base64: undefined }, /file data/u);
  refuse(s, 'WC-118', 'unrelated-source', { ...plans[0], fieldId: field(s, 'LINK').id }, /域的来源|RD field/u);
  s = await write(s, 'WC-118', master, 'two-first', batch(plans), contents(src1, externalContents));
  writeFileSync(path(appendix), changed);
  const revised = await choose(appendix);
  const next = plan(s, revised, 55);
  refuse(s, 'WC-118', 'changed-after-preview', { ...plans[0], base64: revised.base64 }, /源文件版本/u);
  refuse(s, 'WC-118', 'missing-second-source', batch([next[0], { ...next[1], base64: undefined }]), /file data/u);
  refuse(s, 'WC-118', 'stale-second-target', batch([next[0], { ...next[1], tableId: 'missing' }]), /unavailable/u);
  contents(src1, externalContents)(s);
  s = await write(s, 'WC-118', master, 'two-revised', batch(next), contents(revised, ['Visitor intake\t55', 'Ramp access\t56']));
  renameSync(path(appendix), path(appendix + '.offline'));
  await assert.rejects(choose(appendix));
  refuse(s, 'WC-118', 'offline', { ...next[0], base64: '' }, /file data/u);
  s.close();
  await tree.dispatch('workspace.delete', { id: workspace });
  await assert.rejects(inspect(path(newer)), /工作区/u);
  report.revoked = true;
  for (const [name, digest] of Object.entries(report.sources)) assert.equal(hash(original(name)), digest);
  assert.equal(build(), report.build);
  saveReport();
} finally {
  await tree.close();
  if (previous === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = previous;
}
