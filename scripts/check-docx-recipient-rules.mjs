import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { unzipSync, zipSync } from 'fflate';
import { recipientRuleFixtures } from './docx-recipient-rules-cases.mjs';
import { createDocxDocumentSession as open } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';
import { compileDocxArchive } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/compiler/package.js';
import { parseDocxDocumentAst } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/parser/document.js';
import { readDocxXmlPart } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/parser/xmlPart.js';
import { readOoxmlArchive } from '../dist/tree/node_modules/@mokrew/document/dist/opc/opc/package.js';

const fixtures = join(resolve(process.argv[2] ?? '../../test_echo_code/test1'), '__echoink_document_fixtures__', 'docx');
const [standard, legacy, csv] = recipientRuleFixtures;
const input = name => readFileSync(join(fixtures, name));
const sourceName = 'word/mailMerge/' + csv;
const reads = name => open(name, input(name));
const names = snapshot => snapshot.word.blocks.filter(block => block.type === 'paragraph').map(block => block.text);
const select = (session, ordinal, include) => session.apply({ kind: 'word.setMailMergeRecipientIncluded', ordinal, include });
const merged = session => {
  const result = session.exportMailMerge({ destination: 'combined' });
  return open(result.name, Buffer.from(result.base64, 'base64'));
};
const copy = (name, bytes) => {
  const output = process.argv[3];
  if (output) {
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, name), bytes);
  }
};

test('DOCX-P225 honors existing native keyed inclusion rules and persists a selection across file reopening and recipient reorder', async () => {
  const session = reads(standard);
  const initial = session.ast();
  const origin = session.ast().word.mailMergeSource;
  assert.deepEqual(origin.recipientRules, [
    { active: false, column: 0, tag: 'RC0yQg==' }, { active: true, column: 0, tag: 'RC00RA==' },
  ]);
  assert.deepEqual(origin.excludedRecords, [1]);
  assert.ok(names(session.previewMailMerge({ index: 1 })).includes('Recipient: Cleo Ford'));
  assert.ok(names(session.previewMailMerge({ rows: [0, 1, 2], index: 1 })).includes('Source number: 3'));
  assert.ok(!names(merged(session).preview()).includes('Recipient: Bo Chen'));
  select(session, 1, true);
  select(session, 2, false);
  const changed = session.ast();
  assert.equal(changed.mainPart, initial.mainPart);
  assert.deepEqual(changed.word.mailMergeSource.excludedRecords, [2]);
  assert.equal(changed.xmlParts.find(part => part.path === 'word/recipientData.xml').modified, true);
  assert.equal(changed.xmlParts.find(part => part.path === 'word/_rels/settings.xml.rels').modified, true);
  const saved = session.save();
  assert.deepEqual(unzipSync(compileDocxArchive(changed, readOoxmlArchive(input(standard)))), unzipSync(saved));
  const reopened = open(standard, saved);
  assert.equal(session.state().legacyFallbackCount, 0);
  assert.deepEqual(reopened.ast().word.mailMergeSource.excludedRecords, [2]);
  assert.match(reopened.readPart('word/recipientData.xml').toString(), /<w:uniqueTag w:val="RC0zQw=="\/>/u);
  assert.deepEqual(reopened.readPart(sourceName), input(csv));
  assert.equal((await reopened.validateSchema()).issueCount, 0);
  assert.deepEqual(names(merged(reopened).preview()).filter(line => line.startsWith('Recipient:')), ['Recipient: Asha Lane',
    'Recipient: Bo Chen', 'Recipient: Denu Ali']);
  assert.ok(!Object.hasOwn(unzipSync(merged(reopened).serialize()), 'word/recipientData.xml'));
  assert.ok(!Object.hasOwn(unzipSync(merged(reopened).serialize()), sourceName));

  const rewritten = unzipSync(saved);
  const [head, a, b, c, d] = input(csv).toString().trimEnd().split('\r\n');
  rewritten[sourceName] = Buffer.from([head, c, d, a, b].join('\r\n') + '\r\n');
  const reordered = open(standard, zipSync(rewritten));
  assert.deepEqual(reordered.ast().word.mailMergeSource.excludedRecords, [0]);
  assert.deepEqual(names(merged(reordered).preview()).filter(line => line.startsWith('Recipient:')), ['Recipient: Denu Ali',
    'Recipient: Asha Lane', 'Recipient: Bo Chen']);
  copy('docx-78-native-recipient-selection.docx', saved);
});

test('DOCX-P225 consumes Microsoft Word hashed recipient rules and stores padded fallback keys if no unique column exists', async () => {
  const session = reads(legacy);
  assert.deepEqual(session.ast().word.mailMergeSource.excludedRecords, [2]);
  assert.ok(Object.hasOwn(session.ast().word.mailMergeSource.recipientRules[0], 'hash'));
  session.apply({ kind: 'word.setMailMergeMappings', mappings: { ...session.ast().word.mailMergeSource.mappings, Unique: '' } });
  select(session, 1, false);
  const archive = session.save();
  const reopened = open(legacy, archive);
  const rules = reopened.ast().word.mailMergeSource.recipientRules;
  assert.deepEqual(reopened.ast().word.mailMergeSource.excludedRecords, [1, 2]);
  assert.ok(rules.every(rule => rule.column === 62 && Buffer.from(rule.tag, 'base64').length === 128));
  assert.equal((await reopened.validateSchema()).issueCount, 0);
  select(reopened, 1, true);
  select(reopened, 2, true);
  const restored = open(legacy, reopened.save());
  assert.equal(restored.ast().word.mailMergeSource.excludedRecords, undefined);
  assert.ok(!Object.hasOwn(unzipSync(restored.serialize()), 'word/recipientData.xml'));
});

test('DOCX recipient rules preserve the empty and oversized source safeguards after indexing XML parts', () => {
  const rulesPath = 'word/recipientData.xml';
  const archive = unzipSync(input(standard));
  const source = archive[rulesPath];
  archive[rulesPath] = new Uint8Array();
  assert.equal(open(standard, zipSync(archive)).ast().word.mailMergeSource.recipientRules, undefined);

  const entries = readOoxmlArchive(input(standard));
  entries.set(rulesPath, Buffer.concat([source, Buffer.alloc(5 * 1024 * 1024, ' ')]));
  const indexed = readDocxXmlPart(rulesPath, entries);
  assert.equal(parseDocxDocumentAst(entries, standard, [indexed]).word.mailMergeSource.recipientRules, undefined);
});

const settingsLinks='word/_rels/settings.xml.rels';
const recipientPath='word/recipientData.xml';
const transRel='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const strictRel='http://purl.oclc.org/ooxml/officeDocument/relationships';
function recipientPackage(strict, change) {
  const files=unzipSync(input(standard));
  for(const [name,bytes] of Object.entries(files)) {
    if(!/\.(xml|rels)$/u.test(name)) continue;
    const xml=Buffer.from(bytes).toString();
    files[name]=Buffer.from(change(name,strict ? xml.replaceAll(transRel,strictRel)
      .replaceAll('http://schemas.openxmlformats.org/wordprocessingml/2006/main','http://purl.oclc.org/ooxml/wordprocessingml/main') : xml));
  }
  return zipSync(files);
}

test('recipient selection preserves the relationship spelling and family on an AST edit',()=>{
  for(const strict of [true,false]) for(const role of ['recipientData','mailMergeRecipientData']) {
    const ns=strict?strictRel:transRel;
    const bytes=recipientPackage(strict,(part,xml)=>part===settingsLinks
      ? xml.replace(ns+'/mailMergeRecipientData',ns+'/'+role) : xml);
    const doc=open(standard,bytes);
    const before=doc.ast();
    assert.deepEqual(before.word.mailMergeSource.excludedRecords,[1]);
    select(doc,2,false);
    const changed=doc.ast();
    assert.deepEqual(changed.word.mailMergeSource.excludedRecords,[1,2]);
    assert.ok(doc.undo());assert.strictEqual(doc.ast(),before);
    assert.ok(doc.redo());assert.strictEqual(doc.ast(),changed);
    const saved=doc.save(),output=unzipSync(saved);
    const links=Buffer.from(output[settingsLinks]).toString();
    assert.ok(links.includes(ns+'/'+role+'"'));
    assert.equal(links.match(/\/(?:recipientData|mailMergeRecipientData)"/gu)?.length,1);
    assert.deepEqual(open(standard,saved).ast().word.mailMergeSource.excludedRecords,[1,2]);
    assert.deepEqual(Buffer.from(output[sourceName]),input(csv));
    copy('recipients-'+(strict?'strict-':'transitional-')+role+'.docx',saved);
  }
});

test('unknown relationship families cannot contribute records or have their payloads erased',()=>{
  for(const strict of [false,true]) for(const source of [true,false]) {
    const role=source?'mailMergeSource':'mailMergeRecipientData';
    const path=source?sourceName:recipientPath;
    const foreign='urn:unrelated:mail/'+role;
    const bytes=recipientPackage(strict,(part,xml)=>part===settingsLinks
      ? xml.replace((strict?strictRel:transRel)+'/'+role,foreign) : xml);
    const doc=open(standard,bytes),before=doc.ast();
    if(source)assert.equal(before.word.mailMergeSource,undefined);
    else {
      assert.equal(before.word.mailMergeSource.recipientRules,undefined);
      assert.throws(()=>select(doc,2,false),/recipient data relationship/u);
      assert.strictEqual(doc.ast(),before);
    }
    doc.apply({kind:'word.setMailMergeSource',clear:true});
    const saved=doc.save(),output=unzipSync(saved);
    assert.ok(Buffer.from(output[settingsLinks]).toString().includes(foreign));
    assert.deepEqual(output[path],unzipSync(bytes)[path]);
    assert.equal(open(standard,saved).ast().word.mailMergeSource,undefined);
  }
});
