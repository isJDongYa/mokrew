import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import { aLetter, mailMergeFixtures } from './docx-mail-merge-cases.mjs';
import { createDocxDocumentSession as open } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';
import { compileDocxArchive } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/compiler/package.js';
import { flattenWordMailMergeRecord, materializeWordMailMergeRecord } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/wordMailMergeRuntime.js';
import { readOoxmlArchive } from '../dist/tree/node_modules/@mokrew/document/dist/opc/opc/package.js';

const samples = resolve(process.argv[2] ?? '../../test_echo_code/test1');
const output = process.argv[3] && resolve(process.argv[3]);
const root = join(samples, '__echoink_document_fixtures__', 'docx');
const [file, protectedSample, source] = mailMergeFixtures;
const input = readFileSync(join(root, file)), table = readFileSync(join(root, source));
const importSource = { kind: 'word.setMailMergeSource', sourceName: source, dataBase64: table.toString('base64') };
const onlyActive = [0, 2, 3];
const imported = () => {
  const session = open(file, input);
  session.apply(importSource);
  return session;
};
const configured = () => {
  const session = imported();
  const current = session.ast().word.mailMergeSource.mappings;
  session.apply({ kind: 'word.setMailMergeMappings', mappings: { ...current, 'First Name': 'Given', 'Last Name': 'Family' } });
  return session;
};
const results = snapshot => snapshot.word.blocks.filter(block => block.type === 'paragraph').map(block => block.text);
const decoded = file => Buffer.from(file.base64, 'base64');
const part = (ast, path) => ast.xmlParts.find(part => part.path === path);
const docPart = 'word/document.xml';
const settingsPart = 'word/settings.xml';
const settingsRelationships = 'word/_rels/settings.xml.rels';

function copy(name, bytes) {
  if (!output) return;
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, name), bytes);
}

test('DOCX-E232 imports explicit UTF-8 CSV from an unresolved linked source and persists unmodified input in native settings', () => {
  const session = open(file, input);
  assert.deepEqual(session.ast().word.mailMergeSource, { kind: 'external', sourceName: 'Operational-Recipients.csv' });
  assert.throws(() => session.previewMailMerge({ index: 0 }), /Select an available/u);
  const protection = open(protectedSample, readFileSync(join(root, protectedSample)));
  assert.throws(() => protection.apply(importSource), /protected|只读保护/u);
  assert.throws(() => session.apply({ ...importSource, sourceName: 'unsupported.pdf' }), /requires a CSV/u);
  const initial = session.ast();
  const mutation = session.apply(importSource);
  const pending = session.ast();
  assert.equal(pending.mainPart, initial.mainPart);
  assert.deepEqual(mutation.changedParts, ['[Content_Types].xml', settingsRelationships, pending.word.mailMergeSource.partPath, settingsPart]);
  for (const path of ['[Content_Types].xml', settingsRelationships, settingsPart]) assert.equal(part(pending, path).modified, true);
  assert.equal(pending.container.relationshipSets.find(item => item.sourcePart === settingsPart).relationships.some(item =>
    item.resolvedTarget === pending.word.mailMergeSource.partPath && item.type.endsWith('/mailMergeSource')), true);
  const saved = session.save();
  const reopened = open(file, saved);
  const data = reopened.ast().word.mailMergeSource;
  assert.equal(data.kind, 'table');
  assert.equal(data.records.length, 4);
  assert.equal(data.columns[12], 'Dispatch note');
  assert.equal(data.records[0][12], 'Deliver Monday, before noon.\nUse gate three.');
  assert.equal(session.state().legacyFallbackCount, 0);
  assert.deepEqual(reopened.readPart(data.partPath), table);
  assert.match(reopened.readPart('word/settings.xml').toString(), /<w:dataType w:val="textFile"\/>/u);
  const relationships = reopened.readPart('word/_rels/settings.xml.rels').toString();
  assert.match(relationships, /Target="mailMerge\/docx-65-recipients\.csv" TargetMode="Internal"/u);
  assert.doesNotMatch(relationships, /Operational-Recipients/u);
  const resources = readOoxmlArchive(input);
  resources.set(data.partPath, table);
  session.close();
  assert.deepEqual(unzipSync(compileDocxArchive(pending, resources)), unzipSync(saved));
  copy('mail-merge-template-native.docx', saved);
});

test('DOCX-P224/E235 stores and reopens source column names and semantic mappings in native ODSO field structures', () => {
  const session = configured();
  const reopened = open(file, session.save());
  assert.equal(reopened.ast().word.mailMergeSource.mappings['First Name'], 'Given');
  assert.equal(reopened.ast().word.mailMergeSource.mappings['Last Name'], 'Family');
  assert.ok(reopened.ast().word.settings.mailMerge.odso.fieldMappings.some(item => item.mappedName === 'First Name' && item.name === 'Given' && item.column === 1));
  assert.match(reopened.readPart('word/settings.xml').toString(),
    /<w:name w:val="Given"\/><w:mappedName w:val="First Name"\/><w:column w:val="1"\/>/u);
  assert.equal(session.state().legacyFallbackCount, 0);
});

test('DOCX-E236 inserts the Word Next Record field at the requested caret and keeps its native representation', () => {
  const session = configured();
  const paragraph = session.ast().word.blocks.find(block => block.text === 'Additional rule: ');
  session.apply({ kind: 'word.insertField', paragraphId: paragraph.id, offset: paragraph.text.length, representation: 'simple',
    instruction: 'NEXT', result: '' });
  const reopened = open(file, session.save());
  assert.equal(reopened.ast().word.fields.find(field => field.paragraphId === paragraph.id).instruction, 'NEXT');
  assert.equal(session.state().legacyFallbackCount, 0);
});

test('DOCX-E233/E234/E237/E238 and V021/V044/V055–V059/V078 use real recipient source rows without modifying template caches', () => {
  const session = configured();
  const template = session.save();
  const reopened = open(file, template);
  const preview = reopened.previewMailMerge({ rows: onlyActive, index: 0 });
  for (const [label, value] of Object.entries(aLetter)) assert.ok(results(preview).includes(label + ': ' + value), label);
  assert.equal(preview.mailMergePreview.record, 0);
  assert.equal(preview.mailMergePreview.count, 3);
  const incoming = reopened.previewMailMerge({ rows: onlyActive, index: 1 });
  assert.ok(results(incoming).includes('Recipient: Cleo Ford'));
  assert.ok(results(incoming).includes('Source ordinal: 3'));
  assert.ok(results(incoming).includes('Merge ordinal: 2'));
  const skipped = reopened.previewMailMerge({ index: 1 });
  assert.equal(skipped.mailMergePreview.record, 1);
  assert.equal(skipped.mailMergePreview.skipped, true);
  assert.deepEqual(reopened.serialize(), template);
  assert.ok(results(reopened.preview()).includes('Recipient: Previous recipient'));
});

test('DOCX-E239 generates a single native DOCX for multiple recipients with native page sections and no source link or database', () => {
  const session = configured();
  const template = session.save();
  const outputDoc = session.exportMailMerge({ destination: 'combined' });
  assert.equal(outputDoc.count, 3);
  const bytes = decoded(outputDoc);
  const merged = open(outputDoc.name, bytes);
  const content = results(merged.preview());
  assert.ok(content.includes('Recipient: Asha Lane') && content.includes('Recipient: Cleo Ford') && content.includes('Recipient: Denu Ali'));
  assert.ok(!content.includes('Recipient: Bo Chen'));
  assert.equal(merged.ast().word.sections.length, 3);
  assert.equal(merged.ast().word.mailMergeSource, undefined);
  assert.ok(!Object.keys(unzipSync(bytes)).some(path => path.includes('/mailMerge/')));
  assert.doesNotMatch(merged.readPart('word/document.xml').toString(), /MERGEFIELD|MERGEREC|MERGESEQ|NEXTIF|SKIPIF/u);
  assert.deepEqual(session.serialize(), template);
  copy('mail-merge-combined-native.docx', bytes);
});

test('DOCX derived recipient snapshot changes native fields and settings before compiler, sharing unchanged template resources', () => {
  const session = configured();
  const snapshot = session.ast();
  const original = readOoxmlArchive(input);
  const sourcePart = snapshot.word.mailMergeSource.partPath;
  original.set(sourcePart, table);
  const record = materializeWordMailMergeRecord(snapshot, original, file, { rows: [0, 3], index: 0, sequence: 1 });
  assert.equal(record.ast.mainPart.modified, true);
  assert.notEqual(record.ast.mainPart, snapshot.mainPart);
  assert.equal(part(record.ast, settingsPart), part(snapshot, settingsPart));
  assert.deepEqual(record.entries.get(docPart), original.get(docPart));
  assert.ok(results(record.ast).includes('Recipient: Asha Lane'));
  assert.ok(results(snapshot).includes('Recipient: Previous recipient'));
  const flattened = flattenWordMailMergeRecord(record, file);
  assert.equal(flattened.ast.word.mailMergeSource, undefined);
  assert.equal(flattened.entries.has(sourcePart), false);
  assert.equal(part(flattened.ast, settingsPart).modified, true);
  assert.deepEqual(flattened.entries.get(docPart), original.get(docPart));
  const archive = unzipSync(decoded(session.exportMailMerge({ destination: 'separate', rows: [0, 3] })));
  const recipientBytes = Object.values(archive)[0];
  session.close();
  const compiled = compileDocxArchive(flattened.ast, original);
  assert.deepEqual(unzipSync(compiled), unzipSync(recipientBytes));
  const reopened = open(file, compiled);
  assert.ok(results(reopened.ast()).includes('Recipient: Asha Lane'));
  assert.equal(reopened.ast().word.mailMergeSource, undefined);
  copy('mail-merge-detached-recipient-native.docx', compiled);
});

test('DOCX Strict configuration creates settings and recipient parts as one native transaction', async () => {
  const strict = 'docx-37-canal-service-notice-strict.docx';
  const bytes = readFileSync(join(root, strict));
  const session = open(strict, bytes);
  const initial = session.ast();
  assert.throws(() => session.apply({ kind: 'document.batch', commands: [importSource,
    { kind: 'word.setMailMergeRecipientIncluded', ordinal: 4, include: false }] }), /Select a recipient/u);
  assert.equal(session.ast(), initial);
  assert.deepEqual(session.serialize(), bytes);
  session.apply({ kind: 'document.batch', commands: [importSource,
    { kind: 'word.setMailMergeRecipientIncluded', ordinal: 1, include: false }] });
  const pending = session.ast();
  assert.equal(pending.mainPart, initial.mainPart);
  assert.deepEqual(pending.word.mailMergeSource.excludedRecords, [1]);
  assert.equal(pending.xmlParts.find(part => part.path.endsWith('/recipientData.xml') || part.path === 'recipientData.xml').modified, true);
  const save = session.save();
  const reopened = open(strict, save);
  assert.equal(reopened.ast().word.documentFamily, 'strict');
  assert.deepEqual(reopened.ast().word.mailMergeSource.excludedRecords, [1]);
  assert.equal((await reopened.validateSchema()).issueCount, 0);
  copy('docx-37-strict-mail-merge-native.docx', save);
});

test('DOCX-E240 emits each selected recipient in a separate openable native DOCX file', () => {
  const session = configured();
  const archive = unzipSync(decoded(session.exportMailMerge({ destination: 'separate', rows: [0, 3] })));
  const names = Object.keys(archive);
  assert.equal(names.length, 2);
  assert.ok(results(open(names[0], archive[names[0]]).preview()).includes('Recipient: Asha Lane'));
  assert.ok(results(open(names[1], archive[names[1]]).preview()).includes('Recipient: Denu Ali'));
});

test('DOCX-E241 projects the same filtered recipients for actual paginated print preview', () => {
  const session = configured();
  const print = session.exportMailMerge({ destination: 'print', rows: [0, 3] });
  assert.equal(print.recordCount, 2);
  assert.equal(print.word.sections.length, 2);
  const content = results(print);
  assert.ok(content.includes('Recipient: Asha Lane') && content.includes('Recipient: Denu Ali'));
  assert.ok(!content.includes('Recipient: Cleo Ford'));
});

test('DOCX-E242 exposes local email confirmation data from the mapped recipient column', () => {
  const session = configured();
  const { messages } = session.exportMailMerge({ destination: 'email', rows: [0, 3], subject: 'Dispatch verification' });
  assert.deepEqual(messages.map(({ to, subject, valid }) => [to, subject, valid]),
    [['asha@example.org', 'Dispatch verification', true], ['denu@example.org', 'Dispatch verification', true]]);
  assert.match(messages[0].body, /Recipient: Asha Lane/u);
});

test('DOCX-E243 writes a native Number 10 envelope page with real mapped address and optional return lines', () => {
  const session = configured();
  const result = session.exportMailMerge({ destination: 'envelope', rows: onlyActive, index: 1, sender: 'Rail Supply Dispatch\nNorth Office' });
  const envelope = open(result.name, decoded(result));
  const content = results(envelope.preview());
  assert.deepEqual(content, ['Rail Supply Dispatch\nNorth Office', 'Cleo Ford\nAccess Office\n73 Signal Road\nBath BA3 3AA\nUnited Kingdom']);
  assert.equal(envelope.ast().word.pageLayout.width, 684);
  assert.equal(envelope.ast().word.pageLayout.height, 297);
});
