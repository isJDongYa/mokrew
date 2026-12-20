import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import { controlDesignFixtures, boundStoreId, boundPath, namedStation, enteredOperator, editableOrderSample } from './docx-control-design-cases.mjs';
import { compileDocxArchive } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/compiler/package.js';
import { createDocxDocumentSession as open } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';
import { readOoxmlArchive } from '../dist/tree/node_modules/@mokrew/document/dist/opc/opc/package.js';

const fixtureRoot = resolve(process.argv[2] ?? '../../test_echo_code/test1');
const output = process.argv[3];
const directory = join(fixtureRoot, '__echoink_document_fixtures__', 'docx');
const [mapping, protectedForm] = controlDesignFixtures;
const fixtureBytes = name => readFileSync(join(directory, name));
const source = name => open(name, fixtureBytes(name));
const controlByTitle = (session, title) => session.ast().word.contentControls.find(item => item.title === title);
const storePath = 'customXml/item76.xml';
const part = (ast, path) => ast.xmlParts.find(item => item.path === path);

test('DOCX-E219/E220 enumerates real namespaced element and attribute targets and writes native mapping and cached value', async () => {
  const session = source(mapping);
  const control = controlByTitle(session, 'Inspection station');
  const named = session.ast().word.customXmlParts.find(part => part.storeItemId === boundStoreId);
  assert.ok(named.bindingTargets.targets.some(target => target.xpath === boundPath && target.value === namedStation));
  assert.ok(named.bindingTargets.targets.some(target => target.xpath === '/n1:inspection[1]/n1:station[2]/@zone' && target.value === 'West'));
  assert.equal(named.bindingTargets.prefixMappings, 'xmlns:n1="urn:echoink:inspection:forms"');
  assert.equal(control.dataBinding, undefined);
  assert.equal(controlByTitle(session, 'Dispatch reference').dataBinding.xpath, '/fac:inspection[1]/fac:dispatch[1]/fac:reference[1]');
  const binding = { kind: 'word.setContentControlBinding', contentControlId: control.contentControlId, storeItemId: boundStoreId,
    xpath: boundPath, prefixMappings: named.bindingTargets.prefixMappings };
  assert.throws(() => session.apply({ ...binding, xpath: '/n1:inspection[1]/n1:station' }), /single simple-content/u);
  assert.throws(() => session.apply({ ...binding, xpath: '/n1:inspection[1]' }), /single simple-content/u);
  assert.deepEqual(session.serialize(), fixtureBytes(mapping));

  const beforePart = session.readPart(storePath);
  const originalAst = session.ast();
  assert.ok(part(originalAst, storePath));
  assert.deepEqual(session.apply(binding).changedParts, ['word/document.xml']);
  assert.equal(part(session.ast(), storePath), part(originalAst, storePath));
  assert.ok(session.ast().mainPart.modified);
  assert.equal(controlByTitle(session, 'Inspection station').text, namedStation);
  const saved = session.save();
  const reopened = open(mapping, saved);
  assert.deepEqual(reopened.readPart(storePath), beforePart);
  const mapped = controlByTitle(reopened, 'Inspection station');
  assert.equal(mapped.text, namedStation);
  assert.equal(mapped.dataBinding.xpath, boundPath);
  assert.equal(mapped.dataBinding.storeItemId, boundStoreId);
  assert.equal(mapped.dataBinding.prefixMappings, named.bindingTargets.prefixMappings);
  assert.match(reopened.readPart('word/document.xml').toString(), /w:dataBinding w:storeItemID="\{91C44FB0-7601-4ADC-B252-05BF8F760001\}" w:xpath="\/n1:inspection\[1\]\/n1:station\[2\]"/u);

  const previousAst = reopened.ast();
  assert.deepEqual(reopened.apply({ kind: 'word.updateContentControl', contentControlId: mapped.contentControlId,
    value: 'Alternate berth station' }).changedParts, [storePath, 'word/document.xml']);
  assert.equal(part(previousAst, storePath).modified, false);
  assert.equal(part(reopened.ast(), storePath).modified, true);
  assert.equal(controlByTitle(reopened, 'Inspection station').dataBinding.value, 'Alternate berth station');
  const next = open(mapping, reopened.save());
  assert.match(next.readPart(storePath).toString(), /<fac:station zone="West">Alternate berth station<\/fac:station>/u);
  assert.match(next.readPart(storePath).toString(), /<fac:station zone="North">Dockside station C<\/fac:station>/u);
  assert.equal(session.state().legacyFallbackCount, 0);
  assert.equal(reopened.state().legacyFallbackCount, 0);
  assert.equal((await next.validateSchema()).issueCount, 0);
  copy('docx-76-native-mapping.docx', saved);
});

test('DOCX-E231 enforces real forms protection and round-trips only unlocked native text, bound XML, and checkbox values', async () => {
  const session = source(protectedForm);
  const model = session.ast().word;
  assert.equal(model.settings.documentProtection.edit, 'forms');
  assert.equal(model.settings.documentProtection.enforcement, true);
  const locked = controlByTitle(session, 'Supervisory approval');
  const operator = controlByTitle(session, 'Shift operator');
  const checkbox = controlByTitle(session, 'Handover complete');
  assert.equal(locked.lock, 'content');
  assert.throws(() => session.apply({ kind: 'word.updateContentControl', contentControlId: locked.contentControlId, value: 'Unauthorized' }), /窗体保护/u);
  assert.throws(() => session.apply({ kind: 'word.setParagraph', paragraphId: model.blocks[1].id, runs: [{ text: 'Unauthorized' }] }), /窗体保护/u);
  assert.throws(() => session.apply({ kind: 'word.updateContentControlOptions', contentControlId: operator.contentControlId, options: [] }), /窗体保护/u);
  assert.deepEqual(session.serialize(), fixtureBytes(protectedForm));
  session.apply({ kind: 'word.updateContentControl', contentControlId: operator.contentControlId, value: enteredOperator });
  session.apply({ kind: 'word.updateContentControl', contentControlId: checkbox.contentControlId, checked: true });
  const saved = session.save();
  const reopened = open(protectedForm, saved);
  assert.equal(controlByTitle(reopened, 'Shift operator').text, enteredOperator);
  assert.equal(controlByTitle(reopened, 'Handover complete').checked, true);
  assert.equal(controlByTitle(reopened, 'Supervisory approval').text, 'Fixed review record');
  assert.equal(reopened.ast().word.settings.documentProtection.edit, 'forms');
  assert.deepEqual(reopened.readPart('word/settings.xml'), session.readPart('word/settings.xml'));
  assert.match(reopened.readPart(storePath).toString(), /<fac:operator>Elena Mercer<\/fac:operator>/u);
  assert.doesNotMatch(reopened.readPart('word/document.xml').toString(), /Unauthorized/u);
  assert.equal(session.state().legacyFallbackCount, 0);
  assert.equal((await reopened.validateSchema()).issueCount, 0);
  copy('docx-76-native-protected-form.docx', saved);
});

test('linked repeat insert, child fill and delete write current AST parts before compiling against untouched resources', () => {
  const name = 'sample1-content-controls-e2e.docx';
  const original = readFileSync(join(fixtureRoot, '__echoink_docx_e2e__', name));
  const untouched = open(name, original);
  const region = untouched.ast().word.contentControls.find(item => item.id === '8200');
  assert.deepEqual(region.repeatingSection, { allowInsertDelete: false, itemCount: 2 });
  assert.throws(() => untouched.apply({ kind: 'word.insertRepeatingSectionItem', contentControlId: region.contentControlId,
    itemIndex: 0, position: 'after' }), /locked/u);
  assert.deepEqual(Buffer.from(untouched.serialize()), original);
  untouched.close();

  const input = editableOrderSample(original);
  const session = open(name, input);
  const initial = session.ast();
  const group = initial.word.contentControls.find(item => item.id === '8200');
  assert.deepEqual(group.repeatingSection, { title: '订单', allowInsertDelete: true, itemCount: 2 });
  const orderStore = 'customXml/item1.xml';
  const changes = [orderStore, 'word/document.xml'];
  const orderValues = ast => ast.word.contentControls.filter(item => item.title === '订单标题')
    .map(item => [item.id, item.dataBinding.value]);
  assert.deepEqual(orderValues(initial), [['8211', 'Book'], ['8212', 'Pen']]);

  const insert = session.apply({ kind: 'word.insertRepeatingSectionItem', contentControlId: group.contentControlId,
    itemIndex: 0, position: 'after' });
  assert.deepEqual(insert.changedParts, changes);
  const insertedAst = session.ast();
  assert.equal(part(insertedAst, orderStore).modified, true);
  const inserted = insertedAst.word.contentControls.find(item => item.title === '订单标题' && item.repeatingSectionItemIndex === 1);
  assert.equal(inserted.dataBinding.value, '');
  assert.notEqual(inserted.id, '8212');
  const fill = session.apply({ kind: 'word.updateContentControl', contentControlId: inserted.contentControlId, value: 'Sensor clip' });
  assert.deepEqual(fill.changedParts, changes);
  const filledAst = session.ast();
  assert.deepEqual(orderValues(filledAst), [['8211', 'Book'], [inserted.id, 'Sensor clip'], ['8212', 'Pen']]);
  const remove = session.apply({ kind: 'word.deleteRepeatingSectionItem', contentControlId: group.contentControlId, itemIndex: 0 });
  assert.deepEqual(remove.changedParts, changes);
  const finalAst = session.ast();
  assert.deepEqual(orderValues(finalAst), [[inserted.id, 'Sensor clip'], ['8212', 'Pen']]);
  assert.deepEqual(orderValues(initial), [['8211', 'Book'], ['8212', 'Pen']]);
  assert.deepEqual(orderValues(filledAst), [['8211', 'Book'], [inserted.id, 'Sensor clip'], ['8212', 'Pen']]);
  assert.equal(part(initial, orderStore).modified, false);
  assert.equal(part(finalAst, orderStore).modified, true);

  const detached = compileDocxArchive(finalAst, readOoxmlArchive(input));
  assert.deepEqual(unzipSync(detached), unzipSync(session.save()));
  const reopened = open(name, detached);
  assert.deepEqual(orderValues(reopened.ast()), [[inserted.id, 'Sensor clip'], ['8212', 'Pen']]);
  const reopenedStore = Buffer.from(reopened.readPart(orderStore)).toString();
  assert.match(reopenedStore, /<c:title>Sensor clip<\/c:title>/u);
  assert.doesNotMatch(reopenedStore, /<c:title>Book<\/c:title>/u);
  copy('sample1-content-controls-native-repeat.docx', detached);
});

test('Strict source retains its own namespace while inserting and updating standard content controls', async () => {
  const name = 'docx-37-canal-service-notice-strict.docx';
  const session = source(name);
  assert.equal(session.ast().word.documentFamily, 'strict');
  const time = { kind: 'word.insertContentControl', controlType: 'date', title: 'Review date', value: '2026-12-05' };
  const stage = { kind: 'word.insertContentControl', controlType: 'dropdown', title: 'Review state',
    value: 'Hold', choices: ['Hold', 'Approve'] };
  const insert = session.apply({ kind: 'document.batch', commands: [time, stage] });
  assert.ok(session.ast().mainPart.modified);
  assert.deepEqual(insert.changedParts, [session.ast().mainPart.path]);
  const review = controlByTitle(session, 'Review state');
  session.apply({ kind: 'word.updateContentControl', contentControlId: review.contentControlId, value: 'Approve' });
  const saved = session.save();
  const reopened = open(name, saved);
  assert.equal(reopened.ast().word.documentFamily, 'strict');
  assert.equal(controlByTitle(reopened, 'Review date').date.fullDate, '2026-12-05T00:00:00Z');
  assert.equal(controlByTitle(reopened, 'Review state').text, 'Approve');
  assert.equal(controlByTitle(reopened, 'Review state').selectedValue, 'Approve');
  assert.equal((await reopened.validateSchema()).issueCount, 0);
  copy('docx-37-strict-native-controls.docx', saved);
});

function copy(name, bytes) {
  if (!output) return;
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, name), bytes);
}
