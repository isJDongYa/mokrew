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
import { tree } from './document-check.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const artifacts = resolve(process.argv[3] ?? 'dist/test-results/pptx-package-editing');
const packageModule = (name, file) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', name, 'dist', file)));
const { RunningTree } = await packageModule('tree', 'startup.js');
const { createPptxDocumentSession } = await packageModule('growth.document.pptx', 'engine/pptxRuntime/session.js');
const { compilePptxArchive } = await packageModule('growth.document.pptx', 'engine/pptxRuntime/compiler/package.js');
const { applyPptxAstCommand } = await packageModule('growth.document.pptx', 'engine/pptxRuntime/editor/presentationMutations.js');
const { editPptxCustomProperty } = await packageModule('growth.document.pptx', 'engine/pptxRuntime/editor/customProperties.js');
const { readOoxmlArchive, readArchiveText } = await packageModule('document', 'opc/opc/package.js');
const { ooxmlContentTypeForPart, parseOoxmlPackageModel } = await packageModule('document', 'opc/ooxml/packageModel.js');
const { OOXML_NAMESPACE: namespaces } = await packageModule('document', 'opc/ooxml/namespaces.js');

const signed = 'pptx-39-signed-dispatch-register.pptx';
const strict = 'pptx-37-strict-channel-survey.pptx';
const opaque = 'comparison-36-opaque-mce-lexicals.pptx';
const slidePart = 'package/hall/inspection.xml';
const title = 'Dock transfer inspection';
const edited = 'Transfer inspection approved';
const native = (file, bytes = readFileSync(join(fixtures, file))) => createPptxDocumentSession(file, bytes);
const revise = (from, to, slideId = '256') => ({ kind: 'presentation.replaceText', slideId, search: from, replacement: to });
function artifact(name, bytes) {
  mkdirSync(artifacts, { recursive: true });
  writeFileSync(join(artifacts, name), bytes);
}
function branch(source, start = '<mc:Fallback>', end = '</mc:Fallback>') {
  const first = source.indexOf(start);
  assert.ok(first >= 0);
  const last = source.indexOf(end, first);
  assert.ok(last > first);
  return Buffer.from(source.slice(first, last + end.length));
}

test('PPTX-C021 evaluates source signature coverage before emitting the compiled package', () => {
  const original = readFileSync(join(fixtures, signed));
  const source = readOoxmlArchive(original);
  const session = native(signed, original);
  try {
    const initial = session.ast();
    assert.equal(compilePptxArchive(initial, source).signatureState, 'unchanged');
    const untouchedCoverage = editPptxCustomProperty(initial, {
      kind: 'presentation.setCustomProperty', name: 'Inspection docket', valueType: 'i4', value: 8,
    });
    const preserved = compilePptxArchive(untouchedCoverage.ast, source);
    assert.equal(preserved.signatureState, 'preserved');
    assert.ok(!preserved.changedParts.includes(slidePart));
    const retained = native(signed, preserved.bytes);
    try {
      const report = retained.inspectPackage({ section: 'signatures' });
      assert.ok(report.rows.some(row => row.detail.status === 'integrity-valid'));
      assert.ok(report.rows.some(row => row.key === slidePart && row.detail.status === 'match'));
      assert.equal(retained.ast().presentation.package.properties.custom.find(row => row.name === 'Inspection docket').value, 8);
    } finally { retained.close(); }

    const covered = applyPptxAstCommand(initial, revise(title, edited), { sourceEntries: source });
    assert.ok(covered.changed);
    assert.throws(() => compilePptxArchive(covered.ast, source), /original signature coverage/u);
    assert.deepEqual(session.serialize(), original);
    assert.throws(() => session.apply(revise(title, edited)), /digitally signed/u);

    const result = session.apply({ kind: 'document.removeDigitalSignatures' });
    assert.deepEqual(result.changedNodeIds, ['pptx:presentation:package-signatures']);
    assert.equal(session.ast().source, initial.source);
    assert.equal(session.ast().presentation.slides, initial.presentation.slides);
    assert.deepEqual(session.ast().presentation.package.specialParts.signatures, []);
    assert.equal(session.inspectPackage({ section: 'signatures' }).signatureState, 'removal-pending');
    assert.equal(session.apply({ kind: 'document.removeDigitalSignatures' }).changed, false);
    assert.equal(session.apply(revise(title, edited)).changed, true);
    const unsigned = compilePptxArchive(session.ast(), source);
    assert.equal(unsigned.signatureState, 'removed');
    assert.deepEqual(unsigned.bytes, session.serialize());
    const reopened = native(signed, unsigned.bytes);
    try {
      assert.equal(reopened.ast().presentation.slides[0].elements.find(element => element.id === '2').text, edited);
      assert.deepEqual(reopened.inspectPackage({ section: 'signatures' }).rows, []);
    } finally { reopened.close(); }
    artifact('pptx-39-compiler-signature-preserved.pptx', preserved.bytes);
    artifact('pptx-39-compiler-signature-removal.pptx', unsigned.bytes);
  } finally { session.close(); }
});

test('PPTX-V017 retains exact opaque fallback bytes after an edit to the active branch of the same slide part', () => {
  const original = readFileSync(join(fixtures, opaque));
  const before = readArchiveText(readOoxmlArchive(original), slidePart);
  const fallback = branch(before);
  const futureChoice = branch(before, '<mc:Choice Requires="a q">', '</mc:Choice>');
  assert.match(fallback.toString(), /q:stamp = '&#x41;'/u);
  assert.match(fallback.toString(), /<!\[CDATA\[FR-91: preserve & transfer\]\]>/u);
  const opened = native(opaque);
  try {
    const result = opened.apply(revise(title, edited));
    assert.equal(result.changed, true);
    const written = opened.serialize();
    const after = readArchiveText(readOoxmlArchive(written), slidePart);
    assert.notEqual(before, after);
    assert.deepEqual(branch(after), fallback);
    assert.deepEqual(branch(after, '<mc:Choice Requires="a q">', '</mc:Choice>'), futureChoice);
    const active = branch(after, '<mc:Choice Requires="a">', '</mc:Choice>');
    assert.match(active.toString(), /Transfer inspection approved/u);
    assert.equal(opened.undo(), true);
    assert.deepEqual(opened.serialize(), original);
    assert.equal(opened.redo(), true);
    assert.deepEqual(opened.serialize(), written);
    artifact('pptx-36-opaque-fallback-reopened.pptx', written);
    const reopened = native(opaque, written);
    assert.equal(reopened.ast().presentation.slides[0].elements.find(element => element.id === '2').text, edited);
    assert.deepEqual(reopened.serialize(), written);
    reopened.close();
  } finally { opened.close() }
});

test('PPTX-E337 creates, updates and removes native typed custom properties within the source conformance family', async () => {
  const opened = native(strict);
  const custom = session => session.ast().presentation.package.properties.custom;
  const property = (name, valueType, value) => ({ kind: 'presentation.setCustomProperty', name, valueType, value });
  try {
    const initialAst = opened.ast();
    const revision = opened.state().revision;
    const original = readFileSync(join(fixtures, strict));
    for (const [name, type, value] of [['Dispatch reference', 'lpwstr', 'Blue station'],
      ['Checks complete', 'bool', true], ['Reviewed rows', 'i4', 18],
      ['Mean flow', 'r8', 12.25], ['Verified at', 'filetime', '2026-03-18T12:52:00+08:00']]) {
      assert.ok(opened.apply(property(name, type, value)).changed);
    }
    const register = custom(opened);
    assert.deepEqual(register.map(({ name, valueType, value }) => [name, valueType, value]), [
      ['Dispatch reference', 'lpwstr', 'Blue station'], ['Checks complete', 'bool', true],
      ['Reviewed rows', 'i4', 18], ['Mean flow', 'r8', 12.25], ['Verified at', 'filetime', '2026-03-18T04:52:00.000Z'],
    ]);
    assert.equal(opened.ast().source, initialAst.source, 'property edits retain the parser source snapshot');
    assert.equal(opened.ast().presentation.slides, initialAst.presentation.slides, 'AST property edits retain unaffected slides');
    assert.equal(opened.preview().presentation.package.properties.custom, register, 'live view reads current AST');
    const id = register.find(item => item.name === 'Reviewed rows').propertyId;
    assert.throws(() => opened.apply(property('Reviewed rows', 'i4', 20), { baseRevision: revision }), /revision is stale/u);
    assert.equal(opened.apply(property('Reviewed rows', 'i4', 21)).changed, true);
    assert.equal(opened.apply(property('Reviewed rows', 'i4', 21)).changed, false);
    assert.throws(() => opened.apply(property('Reviewed rows', 'i4', 2 ** 31)), /值与选定类型不匹配/u);
    assert.equal(opened.apply({ kind: 'presentation.setCustomProperty', name: 'Checks complete', remove: true }).changed, true);
    const file = opened.serialize();
    artifact('pptx-37-native-custom-properties-reopened.pptx', file);
    const entries = readOoxmlArchive(file);
    const before = readOoxmlArchive(original);
    for (const [path, bytes] of before) {
      if (path !== '[Content_Types].xml' && path !== '_rels/.rels') assert.deepEqual(entries.get(path), bytes, path);
    }
    const model = parseOoxmlPackageModel(entries);
    const customPart = model.propertyParts.custom;
    const relation = model.relationshipSets.find(({ sourcePart }) => !sourcePart).relationships.find(({ resolvedTarget }) => resolvedTarget === customPart);
    assert.equal(relation.type, namespaces.strictRelationshipAttributes + '/customProperties');
    assert.equal(ooxmlContentTypeForPart(model.contentTypes, customPart), 'application/vnd.openxmlformats-officedocument.custom-properties+xml');
    const xml = readArchiveText(entries, customPart);
    assert.match(xml, /purl\.oclc\.org\/ooxml\/officeDocument\/docPropsVTypes/u);
    assert.match(xml, /<vt:i4>21<\/vt:i4>/u);
    const reopened = native(strict, file);
    assert.deepEqual(custom(reopened), custom(opened));
    assert.equal(custom(reopened).find(item => item.name === 'Reviewed rows').propertyId, id);
    assert.equal(custom(reopened).find(item => item.name === 'Reviewed rows').value, 21);
    const schema = await reopened.validateSchema({});
    assert.deepEqual([schema.family, schema.invalidParts], ['strict', 0]);
    reopened.close();
  } finally { opened.close() }
});

test('PPTX custom property compilation follows the current AST after deletion, recreation and undo', () => {
  const property = (name, value) => ({ kind: 'presentation.setCustomProperty', name, valueType: 'lpwstr', value });
  const source = native(strict);
  source.apply(property('Label', 'initial'));
  const authored = source.serialize();
  source.close();
  const opened = native(strict, authored);
  const custom = session => session.ast().presentation.package.properties.custom;
  try {
    const previous = custom(opened)[0];
    const command = { kind: 'document.batch', commands: [
      { kind: 'presentation.setCustomProperty', name: 'Label', remove: true },
      property('3', 'inserted before label'),
      property('Label', 'replacement'),
      property('1', 'inserted after label'),
    ] };
    const result = opened.apply(command);
    assert.equal(result.changed, true);
    assert.deepEqual(result.changedParts, ['docProps/custom.xml']);
    assert.deepEqual(custom(opened).map(item => item.name), ['3', 'Label', '1']);
    assert.notEqual(custom(opened)[1].propertyId, previous.propertyId);
    const saved = opened.serialize();
    const reopened = native(strict, saved);
    try {
      assert.deepEqual(custom(reopened), custom(opened));
    } finally { reopened.close() }
    assert.ok(opened.undo());
    assert.deepEqual(opened.serialize(), authored);
    assert.ok(opened.redo());
    assert.deepEqual(opened.serialize(), saved);
  } finally { opened.close() }
});

test('PPTX-E333/E334/E336 retain signed saved history and restore an independent original snapshot', async () => {
  const root = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-pptx-saved-history-')));
  const prior = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root, 'home');
  const runtime = new RunningTree(join(root, 'state'));
  try {
    const source = join(root, signed);
    const restored = join(root, 'pptx-39-recovered-signed-register.pptx');
    copyFileSync(join(fixtures, signed), source);
    const original = readFileSync(source);
    const workspace = await runtime.dispatch('workspace.add', { path: root, name: 'Dispatch review' });
    const call = (action, args) => runtime.dispatch(action, { workspace: workspace.id, homeWorkspace: workspace.id, ...args });
    const { id } = await call('document.open', { path: source });
    const signatures = async (document = id) => (await call('document.preview', {
      id: document, view: 'presentation-package', section: 'signatures',
    })).content;
    const history = async () => (await call('document.preview', { id, view: 'pptx-file-versions' })).content;
    await call('document.mode', { id, edit: true });
    const originalReport = await signatures();
    assert.equal(originalReport.signatureState, 'present');
    assert.ok(originalReport.rows.some(item => item.detail.status === 'integrity-valid'));
    await assert.rejects(async () => call('document.command', { id, revision: (await call('document.status', { id })).revision, command: revise(title, edited) }), /digitally signed/u);
    const remove = { kind: 'document.removeDigitalSignatures' };
    assert.equal((await call('document.command', { id, revision: (await call('document.status', { id })).revision, command: remove })).dirty, true);
    assert.equal((await signatures()).signatureState, 'removal-pending');
    assert.deepEqual(readFileSync(source), original);
    assert.equal((await call('document.command', { id, revision: (await call('document.status', { id })).revision, direction: 'undo' })).dirty, false);
    const afterUndo = await signatures();
    assert.equal(afterUndo.revision, originalReport.revision + 2);
    assert.equal(afterUndo.outputSnapshot, originalReport.outputSnapshot.replace(/@0$/u, '@2'));
    assert.deepEqual(afterUndo, { ...originalReport, revision: afterUndo.revision, outputSnapshot: afterUndo.outputSnapshot });
    assert.equal((await call('document.command', { id, revision: (await call('document.status', { id })).revision, direction: 'redo' })).dirty, true);
    assert.equal((await signatures()).signatureState, 'removal-pending');
    assert.equal((await call('document.command', { id, revision: (await call('document.status', { id })).revision, command: revise(title, edited) })).dirty, true);
    const displayed = await history();
    assert.equal(displayed.disk.state, 'available');
    assert.equal(displayed.dirty, true);
    assert.equal(displayed.backup, undefined);
    await call('document.save', { id });
    const saved = readFileSync(source);
    assert.equal((await signatures()).signatureState, 'removed');
    const report = await history();
    assert.equal(report.dirty, false);
    assert.equal(report.backup.version, displayed.disk.file.version);
    assert.notEqual(report.backup.version, report.disk.file.version);
    await call('document.save', { id });
    assert.equal((await history()).backup.version, report.backup.version);
    const restore = { id, copy: 'pptx-backup', revision: report.revision, version: report.backup.version };
    await assert.rejects(() => call('document.save', { ...restore, version: 'incorrect', path: restored }), /备份已变更/u);
    await assert.rejects(() => call('document.save', { ...restore, path: source }), /独立的演示文稿副本路径/u);
    assert.equal((await call('document.save', { ...restore, path: restored })).path, restored);
    assert.deepEqual(readFileSync(source), saved);
    assert.deepEqual(readFileSync(restored), original);
    const incoming = (await call('document.open', { path: restored })).id;
    const restoredReport = await signatures(incoming);
    assert.equal(restoredReport.revision, 0);
    assert.notEqual(restoredReport.outputSnapshot, originalReport.outputSnapshot);
    assert.deepEqual(restoredReport, { ...originalReport, outputSnapshot: restoredReport.outputSnapshot });
    const viewed = (await call('document.preview', { id: incoming })).content.presentation;
    assert.equal(viewed.slides[0].elements.find(item => item.id === '2').text, title);
    const unsigned = native(signed, saved);
    assert.equal(unsigned.ast().presentation.slides[0].elements.find(item => item.id === '2').text, edited);
    assert.deepEqual(unsigned.inspectPackage({ section: 'signatures' }).rows, []);
    unsigned.close();
    artifact('pptx-39-saved-unsigned-register.pptx', saved);
    artifact('pptx-39-recovered-exact-legacy-signature.pptx', original);
  } finally {
    await runtime.close();
    if (prior === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = prior;
    rmSync(root, { recursive: true, force: true });
  }
});
