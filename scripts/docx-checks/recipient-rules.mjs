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
import { documentCheck, installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync, zipSync } from 'fflate';
import { duplicateRecipientPart, recipientRuleFixtures } from '../docx-recipient-rules-cases.mjs';

const checkFiles = documentCheck('docx', 'recipient-rules');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { parseDocxDocumentAst } = await installed('growth.document.docx/dist/engine/docxRuntime/parser/document.js');
const { readDocxXmlPart } = await installed('growth.document.docx/dist/engine/docxRuntime/parser/xmlPart.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');

const fixtures = checkFiles.fixtures;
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
  const output = checkFiles.output;
  writeFileSync(join(output, name), bytes);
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
  assert.equal(parseDocxDocumentAst(entries, standard, { xmlParts: [indexed] }).word.mailMergeSource.recipientRules, undefined);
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

for(const strict of [false,true])test('PT-17 recipient binding and offline caches '+(strict?'Strict':'Transitional'),()=>{
  const ns=strict?strictRel:transRel;
  const copyWithText=()=>unzipSync(recipientPackage(strict,(part,xml)=>part==='word/document.xml'?
    xml.replace('<w:body>','<w:body><w:p><w:r><w:t>Before</w:t></w:r></w:p>'):xml));
  const saveNeighbor=(doc,input,tag)=>{
    const original=doc.ast(),old=doc.serialize();
    const paragraph=original.word.blocks[0];
    assert.equal(paragraph.text,'Before');
    doc.apply({kind:'word.setParagraph',paragraphId:paragraph.id,runs:[{text:'After'}]});
    const changed=doc.ast();
    assert.ok(doc.undo());assert.equal(doc.ast(),original);assert.deepEqual(doc.serialize(),old);
    assert.ok(doc.redo());assert.equal(doc.ast(),changed);
    const saved=doc.save(),output=unzipSync(saved);
    for(const part of ['word/settings.xml',settingsLinks,recipientPath,sourceName,'word/recipientData2.xml']){
      if(input[part])assert.deepEqual(output[part],new Uint8Array(input[part]));
    }
    copy('pt17-'+(strict?'strict-':'transitional-')+tag+'.docx',saved);
    const reopened=open(standard,saved);
    assert.equal(reopened.ast().word.blocks[0].text,'After');
    assert.deepEqual(reopened.ast().word.fields.map(f=>f.result),original.word.fields.map(f=>f.result));
    assert.deepEqual(reopened.ast().word.settings.mailMerge,original.word.settings.mailMerge);
    return reopened;
  };
  const modify=(files,part,before,after)=>{
    const xml=Buffer.from(files[part]).toString(),next=xml.replace(before,after);
    assert.notEqual(xml,next);files[part]=Buffer.from(next);
  };
  const cases=[
    ['two-parts','ambiguous',duplicateRecipientPart],
    ['two-references','ambiguous',p=>modify(p,'word/settings.xml','<w:recipientData r:id="rId71"/>','$&$&')],
    ['other-family','unresolved',p=>modify(p,settingsLinks,ns+'/mailMergeRecipientData','urn:other/mailMergeRecipientData')],
    ['external-recipient','invalid-target',p=>modify(p,settingsLinks,'Target="recipientData.xml" TargetMode="Internal"','Target="recipientData.xml" TargetMode="External"')],
    ['other-root','invalid-part',p=>modify(p,recipientPath,/:recipients\b/gu,':settings')],
    ['wrong-content-type','invalid-part',p=>modify(p,'[Content_Types].xml','wordprocessingml.mailMergeRecipientData+xml','wordprocessingml.settings+xml')],
  ];
  for(const [tag,problem,mutate] of cases){
    const files=copyWithText();mutate(files);
    const doc=open(standard,zipSync(files)),initial=doc.ast(),old=doc.serialize();
    const check=session=>{
      const word=session.ast().word;
      assert.equal(word.settings.mailMerge.odso.recipientDataPartPath,undefined,tag);
      assert.equal(word.mailMergeSource.recipientProblem,problem,tag);
      assert.equal(word.mailMergeSource.recipientRules,undefined);
      const fields=session.read({scope:'fields'}).word;
      assert.equal(fields.mailMergeSource.recipientProblem,problem,tag);
      assert.equal(fields.mailMergeSource.records,undefined);
      assert.throws(()=>select(session,1,false),/recipient data relationship/u);
      assert.throws(()=>session.previewMailMerge({index:0}),/recipient data relationship/u);
      assert.throws(()=>session.exportMailMerge({destination:'combined'}),/recipient data relationship/u);
    };
    check(doc);assert.equal(doc.ast(),initial);assert.deepEqual(doc.serialize(),old);
    const reopened=saveNeighbor(doc,files,tag);check(reopened);reopened.close();doc.close();
  }
  const external=copyWithText();
  modify(external,settingsLinks,'Target="mailMerge/'+csv+'" TargetMode="Internal"','Target="mailMerge/'+csv+'" TargetMode="External"');
  modify(external,'word/settings.xml','<w:recipientData','<w:fieldMapData><w:type w:val="dbColumn"/><w:name w:val="Given"/><w:mappedName w:val="First Name"/><w:column w:val="1"/></w:fieldMapData><w:recipientData');
  const doc=open(standard,zipSync(external));
  const offline=session=>{
    const word=session.ast().word;
    assert.deepEqual(word.mailMergeSource,{kind:'external',sourceName:csv});
    assert.equal(word.settings.mailMerge.dataSourcePartPath,undefined);
    assert.equal(word.settings.mailMerge.odso.sourcePartPath,undefined);
    const [mapping]=word.settings.mailMerge.odso.fieldMappings;
    assert.deepEqual([mapping.name,mapping.mappedName,mapping.column],['Given','First Name',1]);
    assert.throws(()=>session.previewMailMerge({index:0}),/available/u);
  };
  offline(doc);
  const saved=saveNeighbor(doc,external,'external');offline(saved);saved.close();doc.close();
});
