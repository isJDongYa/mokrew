import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { controlDesignFixtures, boundStoreId, boundPath, namedStation, enteredOperator } from './docx-control-design-cases.mjs';
import { createDocxDocumentSession as open } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';

const fixtureRoot = resolve(process.argv[2] ?? '../../test_echo_code/test1');
const output = process.argv[3];
const directory = join(fixtureRoot, '__echoink_document_fixtures__', 'docx');
const [mapping, protectedForm] = controlDesignFixtures;
const fixtureBytes = name => readFileSync(join(directory, name));
const source = name => open(name, fixtureBytes(name));
const controlByTitle = (session, title) => session.ast().word.contentControls.find(item => item.title === title);
const storePath = 'customXml/item76.xml';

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
  session.apply(binding);
  const saved = session.save();
  const reopened = open(mapping, saved);
  assert.deepEqual(reopened.readPart(storePath), beforePart);
  const mapped = controlByTitle(reopened, 'Inspection station');
  assert.equal(mapped.text, namedStation);
  assert.equal(mapped.dataBinding.xpath, boundPath);
  assert.equal(mapped.dataBinding.storeItemId, boundStoreId);
  assert.equal(mapped.dataBinding.prefixMappings, named.bindingTargets.prefixMappings);
  assert.match(reopened.readPart('word/document.xml').toString(), /w:dataBinding w:storeItemID="\{91C44FB0-7601-4ADC-B252-05BF8F760001\}" w:xpath="\/n1:inspection\[1\]\/n1:station\[2\]"/u);

  reopened.apply({ kind: 'word.updateContentControl', contentControlId: mapped.contentControlId, value: 'Alternate berth station' });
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

function copy(name, bytes) {
  if (!output) return;
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, name), bytes);
}
