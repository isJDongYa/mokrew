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
import { channel } from 'node:diagnostics_channel';
import { test } from 'node:test';
import { createHash, X509Certificate } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync, zipSync } from 'fflate';

const checkFiles = documentCheck('docx', 'package');
const { documentFormat } = await installed('contracts/dist/file-format.js');
const { create } = await installed('growth.document.docx/dist/format.js');
const { createDocxDocumentSession: open, createDocxDocumentSessionWithPassword: unlock, inspectDocxContainer } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { relationshipTransform } = await installed('document/dist/opc/ooxml/digitalSignatures.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');

const source = checkFiles.root;
const output = checkFiles.output;

const folder = join(source, '__echoink_document_fixtures__', 'docx');
const base = 'docx-41-package-ledger.docx', signed = 'docx-41-signed-ledger.docx';
const pieces = 'docx-41-interleaved-ledger.docx', aliases = 'docx-41-uri-ledger.docx';
const templates = ['docm','dotx','dotm'].map(suffix => 'docx-41-identity.' + suffix);
const encrypted = ['docx-41-standard-password.docx','docx-41-agile-password.docx'];
const password = 'Registry-A41-Only';
const body = 'word/document.xml', relations = 'word/_rels/document.xml.rels';
const origin = '_xmlsignatures/origin.sigs', seal = '_xmlsignatures/sig1.xml', cert = '_xmlsignatures/cert.cer';
const fixture = name => readFileSync(join(folder, name));
const load = name => open(name, fixture(name));
const pkg = session => session.preview().wordPackage;
const word = session => session.preview().word.blocks.flatMap(block => block.runs ?? []).map(run => run.text).join(' ');
const text = 'Custody verified by station A41.';
const change = { kind: 'word.insertParagraph', text };
const signature = session => pkg(session).signatures[0];
function edit(session, mutation = change) {
  assert.equal(session.apply(mutation).changed, true);
}
function save(session, name) {
  writeFileSync(join(output, name), session.save());
  return open(name, readFileSync(join(output, name)));
}
function variant(name, mutate) {
  const entries = unzipSync(fixture(name));
  mutate(entries);
  return zipSync(entries);
}
function replace(entries, key, old, next) {
  const xml = Buffer.from(entries[key]).toString('utf8');
  assert.ok(xml.includes(old));
  entries[key] = Buffer.from(xml.replace(old, next));
}

test('DOCX-P003 identifies template and macro-enabled Word by main part content type', () => {
  for (const [offset, name] of templates.entries()) {
    const identity = ['macroDocument','template','macroTemplate'][offset];
    assert.equal(documentFormat(name), 'docx');
    const session = load(name);
    assert.equal(pkg(session).identity, identity);
    edit(session);
    assert.equal(pkg(save(session, name)).identity, identity);
  }
});
test('DOCX-P023 recognizes a signature and all covered parts', () => {
  const result = signature(load(signed));
  assert.equal(result.status, 'integrity-valid');
  assert.deepEqual(result.coverage.map(item => item.part), [body, relations]);
  assert.deepEqual(result.coverage.map(item => item.status), ['match','match']);
});
test('DOCX-P024 distinguishes Standard and Agile encryption profiles', () => {
  assert.deepEqual(encrypted.map(name => inspectDocxContainer(fixture(name))), [
    { kind:'encrypted', method:'standard', version:'4.2' }, { kind:'encrypted', method:'agile', version:'4.4' },
  ]);
});
test('DOCX-P025 unlocks both profiles and reopens encrypted edits', async () => {
  for (const name of encrypted) {
    const session = await unlock(name, fixture(name), { password });
    assert.match(word(session), /Package Custody Register/);
    edit(session);
    assert.throws(() => session.serialize(), /encrypted source/u);
    writeFileSync(join(output, name), session.saveEncrypted({ password }));
    const bytes = readFileSync(join(output, name));
    assert.equal(inspectDocxContainer(bytes).method, 'agile');
    await assert.rejects(unlock(name, bytes, { password:'wrong' }), { code:'INVALID_OFFICE_PASSWORD' });
    const saved = await unlock(name, bytes, { password });
    assert.ok(word(saved).includes(text));
    assert.deepEqual(saved.readPart('word/media/image1.png'), session.readPart('word/media/image1.png'));
  }
});
test('DOCX-P028 recognizes relabeled legacy Word and mislabeled OOXML', async () => {
  const legacy = readFileSync(join(source, 'files', 'sample5.doc'));
  assert.deepEqual(inspectDocxContainer(legacy), { kind:'legacy-word' });
  const engine = create();
  try {
    for (const name of ['legacy.doc','legacy.docx']) await assert.rejects(engine.open({
      id:name, name, bytes:legacy, history:[], cleanCursor:0, cursor:0,
    }), /旧版二进制 Word/);
  const mislabeled = 'docx-41-relabelled-package.docm';
  const doc = pkg(load(mislabeled));
    assert.deepEqual([doc.identity, doc.extensionMismatch, doc.expectedExtension], ['document', true, '.docx']);
  assert.deepEqual(fixture('docx-41-legacy-identity.docx'), legacy);
  } finally { await engine.release() }
});
test('DOCX-P038 diagnoses a CRC mismatch at its exact ZIP entry', () => {
  const bytes = fixture('docx-41-invalid-document-crc.docx');
  assert.throws(() => open(base, bytes), /ZIP checksum.*word\/document.xml/u);
});
test('DOCX-P039 joins interleaved manifest and document pieces before the native edit', () => {
  const session = load(pieces), normal = load(base);
  for (const part of [body, '[Content_Types].xml']) assert.deepEqual(session.readPart(part), normal.readPart(part));
  edit(session);
  assert.ok(word(save(session, pieces)).includes(text));
});
test('DOCX-P040 requires the last piece and every preceding numbered piece', () => {
  for (const mutate of [
    entries => { delete entries[body + '/[2].last.piece'] },
    entries => { delete entries[body + '/[1].piece'] },
    entries => { entries[body + '/[1].last.piece'] = new Uint8Array() },
    entries => { entries[body] = load(base).readPart(body) },
  ]) assert.throws(() => open(pieces, variant(pieces, mutate)), /interleaved.*word\/document.xml/u);
});
test('DOCX-P044 resolves the package signature origin', () => {
  assert.deepEqual(pkg(load(signed)).signatureOrigins, [origin]);
  assert.deepEqual([signature(load(signed)).origin, signature(load(signed)).part], [origin, seal]);
});
test('DOCX-P045 reads the timestamp with its original time-zone offset', () => {
  const { signingTime, timeFormat } = signature(load(signed));
  assert.equal(signingTime, '2026-01-19T12:40:09+02:00');
  assert.equal(new Date(signingTime).toISOString(), '2026-01-19T10:40:09.000Z');
  assert.equal(timeFormat, 'YYYY-MM-DDThh:mm:ssTZD');
});
test('DOCX-P046 reports both relationship selector kinds', () => {
  const { selectedIds, selectedTypes } = signature(load(signed)).coverage[1];
  assert.deepEqual(selectedIds, ['rId3']);
  assert.deepEqual(selectedTypes, ['http://schemas.openxmlformats.org/officeDocument/2006/relationships/image']);
});
test('DOCX-P047 performs relationship selection, order, mode defaulting and canonicalization', () => {
  const session = load(signed);
  const { selectedIds, selectedTypes } = signature(session).coverage[1];
  const rel = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const styles = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles';
  const [image] = selectedTypes;
  const xml = '<p:Relationships xmlns:p="' + rel + '" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:u="urn:ignored" mc:Ignorable="u">' +
    '<p:Relationship Type="' + image + '" Target="media/image1.png" Id="rId9"/> <!-- omitted -->' +
    '<u:Relationship Id="unrecognized"/><p:Relationship Type="' + styles + '" Target="styles.xml" Id="rId3"/>' +
    '<p:Relationship Type="' + styles + '" Target="b.xml" Id="rId8"/></p:Relationships>';
  const expected = '<Relationships xmlns="' + rel + '">' +
    '<Relationship Id="rId3" Target="styles.xml" TargetMode="Internal" Type="' + styles + '"></Relationship>' +
    '<Relationship Id="rId9" Target="media/image1.png" TargetMode="Internal" Type="' + image + '"></Relationship></Relationships>';
  assert.equal(relationshipTransform(xml, selectedIds, selectedTypes), expected);
  assert.ok(session.readPart(seal).toString().includes(createHash('sha256').update(expected).digest('base64')));
});
test('DOCX-P048 detects changed bytes in a covered part even after rebuilding the ZIP CRC', () => {
  const data = variant(signed, parts => replace(parts, body, 'measured depth 42', 'measured depth 43'));
  const result = signature(open(signed, data));
  assert.deepEqual(result.coverage.map(item => item.status), ['mismatch','match']);
  assert.equal(result.status, 'invalid');
});
test('DOCX-P049 distinguishes a covered relationship from an unrelated relationship', () => {
  const changed = variant(signed, parts => replace(parts, relations, 'Target="styles.xml"', 'Target="stylesWithEffects.xml"'));
  const unrelated = variant(signed, parts => replace(parts, relations, '</Relationships>',
    '<Relationship Id="rIdA41" Type="urn:echoink:fixture:provenance" Target="settings.xml"/></Relationships>'));
  assert.equal(signature(open(signed, changed)).coverage[1].status, 'mismatch');
  assert.equal(signature(open(signed, unrelated)).status, 'integrity-valid');
});
test('DOCX-C021 checks the emitted package against original signature coverage before writing', () => {
  const source = load(signed);
  const ast = source.ast();
  const inputs = revise => readOoxmlArchive(variant(signed, revise));
  const covered = inputs(parts => replace(parts, body, 'measured depth 42', 'measured depth 43'));
  const changedRelationship = inputs(parts => replace(parts, relations, 'Target="styles.xml"', 'Target="stylesWithEffects.xml"'));
  for (const resources of [covered, changedRelationship]) {
    assert.throws(() => compileDocxArchive(ast, resources), /digital signature coverage or integrity would change/u);
  }
  const uncovered = inputs(parts => replace(parts, relations, '</Relationships>',
    '<Relationship Id="rIdA41" Type="urn:echoink:fixture:provenance" Target="settings.xml"/></Relationships>'));
  const saved = compileDocxArchive(ast, uncovered);
  const reopened = open(signed, saved);
  assert.deepEqual(pkg(reopened).signatures, pkg(source).signatures);
  assert.equal(signature(reopened).status, 'integrity-valid');
  assert.match(reopened.readPart(relations).toString(), /rIdA41/u);
  writeFileSync(join(output, 'docx-41-uncovered-relationship.docx'), saved);
});
test('DOCX-P050 keeps unresolved certificate information and external X.509 bytes', () => {
  const session = load(signed);
  const [known, unknown] = signature(session).certificates;
  assert.equal(known.fingerprint, new X509Certificate(session.readPart(cert)).fingerprint256);
  assert.equal(known.validation, 'untrusted');
  assert.deepEqual(unknown, { part:seal, validation:'unavailable', encoded:'QUJD' });
  const reopened = save(session, signed);
  for (const part of [cert,seal]) assert.deepEqual(reopened.readPart(part), session.readPart(part));
});
test('DOCX-P053 resolves case-equivalent logical part URIs and content-type registrations', () => {
  const session = load(aliases);
  assert.equal(pkg(session).documentPart, body);
  assert.deepEqual(session.readPart('WORD/DOCUMENT.XML'), session.readPart(body));
  edit(session);
  const reopened = save(session, aliases);
  assert.ok(word(reopened).includes(text));
  assert.match(reopened.readPart('_rels/.rels').toString(), /WORD\/DOCUMENT.XML/u);
  assert.equal(reopened.entries().has('WORD/DOCUMENT.XML'), false);
});
test('DOCX-P055 diagnoses an invalid external URI at its exact relationship and keeps a valid relative URI', () => {
  const session = load(aliases);
  assert.deepEqual(pkg(session).invalidExternalUris, [{ part:relations, id:'legacyExternal', target:'https://example.test/route%Q0' }]);
  assert.ok(session.readPart(relations).toString().includes('../maps/custody%20registry.pdf#page=2'));
  assert.deepEqual(open(aliases, session.serialize()).readPart(relations), session.readPart(relations));
});
test('DOCX-P057 preserves signature and certificate bytes until an explicit removal', () => {
  const session = load(signed);
  const original = session.ast();
  assert.throws(() => session.apply(change), /digitally signed/u);
  assert.deepEqual(session.save(), fixture(signed));
  edit(session, { kind:'document.removeDigitalSignatures' });
  assert.equal(pkg(session).signatures.length, 0);
  const unsigned = session.ast();
  assert.equal(unsigned.mainPart, original.mainPart);
  assert.equal(unsigned.xmlParts.find(part => part.path === '_rels/.rels')?.modified, true);
  assert.equal(unsigned.xmlParts.find(part => part.path === '[Content_Types].xml')?.modified, true);
  assert.deepEqual(unsigned.container.signatureInspection, { origins: [], signatures: [] });
  const compiled = unzipSync(compileDocxArchive(unsigned, readOoxmlArchive(fixture(signed))));
  assert.deepEqual(compiled, unzipSync(session.serialize()));
  for (const part of [origin, seal, cert]) assert.equal(compiled[part], undefined, part);
  assert.ok(session.undo());
  assert.equal(session.ast(), original);
  assert.deepEqual(session.serialize(), fixture(signed));
  assert.ok(session.redo());
  assert.equal(session.ast(), unsigned);
  edit(session);
  const reopened = save(session, 'docx-41-explicitly-unsigned.docx');
  assert.equal(pkg(reopened).signatures.length, 0);
  assert.ok(word(reopened).includes(text));
  assert.deepEqual(reopened.readPart('word/media/image1.png'), load(signed).readPart('word/media/image1.png'));
});
test('DOCX-V003 validates authored part registrations', () => {
  for (const name of [base, aliases, pieces, signed, ...templates]) for (const part of load(name).ast().container.parts) {
    if (part.path !== '[Content_Types].xml') assert.ok(part.contentType, name + ' · ' + part.path);
  }
});
test('DOCX-V004 traces the relationship graph from its root to the re-opened media', () => {
  const session = load(base);
  const graph = value => value.ast().container.relationshipSets;
  const registered = graph(session);
  assert.ok(registered.find(set => set.sourcePart === '').relationships.some(rel => rel.type.endsWith('/officeDocument') && rel.resolvedTarget === body));
  assert.ok(registered.find(set => set.sourcePart === body).relationships.some(rel => rel.type.endsWith('/image') && rel.targetMode === 'Internal' && rel.resolvedTarget === 'word/media/image1.png'));
  assert.deepEqual(pkg(session).missingTargets, []);
  edit(session);
  assert.deepEqual(graph(open(base, session.serialize())), registered);
});
test('DOCX-V005 verifies the MCE source extension bytes across native editing', () => {
  const name = 'docx-36-north-weir-package-ledger.docx';
  const session = load(name), extension = xml => xml.match(/<old:record[\s\S]*?<\/old:record>/u)?.[0];
  const part = pkg(session).documentPart;
  const before = extension(session.readPart(part).toString());
  assert.ok(before);
  edit(session);
  assert.equal(extension(open(name, session.serialize()).readPart(part).toString()), before);
});
test('DOCX-V009 saves untouched files byte-for-byte', () => {
  for (const name of [base, pieces, aliases, signed, ...templates]) assert.deepEqual(load(name).save(), fixture(name), name);
  assert.throws(() => compileDocxArchive(load(signed).ast(), readOoxmlArchive(fixture(signed)), 'full'),
    /Remove digital signatures/u);
});
test('DOCX-V010 edits a single paragraph and preserves every other part byte-for-byte', () => {
  const original = load(base), session = load(base);
  const paragraph = session.preview().word.blocks.find(item => item.text === 'Registry witness: measured depth 42 metres.');
  edit(session, { kind:'word.setParagraph', paragraphId:paragraph.id, runs:[{ text:'Registry witness: measured depth 43 metres.' }] });
  const reopened = save(session, 'docx-41-word-edited.docx');
  assert.match(word(reopened), /measured depth 43 metres/u);
  assert.deepEqual([...reopened.entries().keys()].sort(), [...original.entries().keys()].sort());
  for (const part of original.entries().keys()) if (part !== body) assert.deepEqual(reopened.readPart(part), original.readPart(part), part);
});
test('DOCX-V018 prompts again after a wrong password and keeps the source intact', async () => {
  const format = create();
  try {
    const name = encrypted[1], id = 'a41-encrypted-test';
    const args = { id, name, bytes:fixture(name), history:[], cleanCursor:0, cursor:0 };
    await assert.rejects(format.open(args), { code:'office-password-required' });
    await assert.rejects(format.open({ ...args, password:'wrong' }), { code:'office-password-required' });
    await format.open({ ...args, password });
    assert.equal((await format.project(id, {})).wordPackage.identity, 'document');
    assert.deepEqual(await format.serialize(id, true), fixture(name));
  } finally { await format.release() }
});
test('DOCX-E265 serializes saved Word content with the selected new password', async () => {
  const format = create();
  try {
    const name = base, id = 'a41-protection-save';
    await format.open({ id, name, bytes:fixture(name), history:[], cleanCursor:0, cursor:0 });
    assert.equal(format.apply(id, change).changed,true);
    const newPassword = 'New ledger password – 河道';
    const bytes = await format.serialize(id, false, { password:newPassword });
    assert.equal(inspectDocxContainer(bytes).method, 'agile');
    assert.equal(Buffer.from(bytes).includes(Buffer.from(text)), false);
    await assert.rejects(unlock(name, bytes, { password }), { code:'INVALID_OFFICE_PASSWORD' });
    assert.ok(word(await unlock(name, bytes, { password:newPassword })).includes(text));
    writeFileSync(join(output, 'docx-41-new-password.docx'), bytes);
  } finally { await format.release() }
});
test('DOCX-E266 exposes signature integrity and keeps ordinary saves byte-identical', async () => {
  const format = create();
  try {
    const name = signed, id = 'a41-seal-test';
    await format.open({ id, name, bytes:fixture(name), history:[], cleanCursor:0, cursor:0 });
    assert.equal((await format.project(id, {})).wordPackage.signatures[0].status, 'integrity-valid');
    assert.throws(() => format.apply(id, change), /digitally signed/u);
    assert.deepEqual(await format.serialize(id, true), fixture(signed));
  } finally { await format.release() }
});
test('DOCX-E268 identifies and preserves the original inert VBA resource through editing', () => {
  const session = load(templates[0]), [macro] = pkg(session).macros;
  const mime = session.ast().container.parts.find(part => part.path === macro).contentType;
  assert.deepEqual([macro,mime], ['word/vbaProject.bin', 'application/vnd.ms-office.vbaProject']);
  edit(session);
  const reopened = open(templates[0], session.serialize());
  assert.deepEqual(reopened.readPart(macro), session.readPart(macro));
  assert.deepEqual(pkg(reopened).macros, [macro]);
});
function insertJpeg(session) {
  const image = readFileSync(join(source, 'files', 'monalisa-500x500.jpg'));
  const paragraph = session.preview().word.blocks.find(item => item.runs?.map(run => run.text).join('').startsWith('Registry witness'));
  edit(session, { kind:'word.insertImage', paragraphId:paragraph.id, offset:0, width:45, height:45,
    fileName:'monalisa-500x500.jpg', mimeType:'image/jpeg', base64:image.toString('base64') });
  return image;
}
test('DOCX-E289 registers a new media content type in the saved package', () => {
  const session = load(base);
  assert.equal(session.ast().container.contentTypes.defaults.jpg, undefined);
  const jpeg = insertJpeg(session);
  const reopened = save(session, 'docx-41-insert-jpeg.docx');
  const matching = reopened.ast().container.parts.find(part => part.path.startsWith('word/media/') && part.contentType === 'image/jpeg');
  assert.ok(matching);
  assert.deepEqual(reopened.readPart(matching.path), jpeg);
});
test('DOCX-E290 adds a reachable internal relationship for new media', () => {
  const session = load(base), before = session.ast().container.relationshipSets.find(set => set.sourcePart === body).relationships.length;
  insertJpeg(session);
  const reopened = save(session, 'docx-41-media-relationship.docx');
  const set = reopened.ast().container.relationshipSets.find(item => item.sourcePart === body);
  assert.equal(set.relationships.length, before + 1);
  const rel = set.relationships.find(item => /\.jpg$/u.test(item.target));
  assert.equal(rel.targetMode, 'Internal');
  assert.ok(reopened.readPart(rel.resolvedTarget).length > 1024);
});
test('DOCX-E291 reuses original media bytes after inserting unrelated media', () => {
  const session = load(base), old = session.readPart('word/media/image1.png');
  insertJpeg(session);
  assert.deepEqual(save(session, 'docx-41-media-retained.docx').readPart('word/media/image1.png'), old);
});
test('DOCX-E292 preserves both Strict and Transitional conformance through ordinary saving', () => {
  for (const [name, mode, rel] of [
    ['docx-37-canal-service-notice-strict.docx','strict','http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument'],
    [base,'transitional','http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument'],
  ]) {
    const session = load(name);
    edit(session);
    const reopened = open(name, session.save());
    assert.equal(pkg(reopened).schemaFamily, mode);
    assert.ok(word(reopened).includes(text));
    assert.ok(reopened.ast().container.relationshipSets.find(set => set.sourcePart === '').relationships.some(item => item.type === rel));
  }
});

test('DOCX-K-068 encrypted input and signed export have distinct and credential-free diagnostics',async()=>{
  const engine=channel('mokrew.docx.engine'),observed=[], log=record=>observed.push(record);
  engine.subscribe(log);
  try {
    for(const name of encrypted) {
      const format=create(),id='guarded',args={id,name,bytes:fixture(name),history:[],cleanCursor:0,cursor:0};
      try {
        for (const attempt of [undefined,'invalid-fixture-key']) {
          await assert.rejects(format.open({...args,password:attempt}),error=>{
            assert.equal(error.code,'office-password-required');
            assert.ok(!error.message.includes('invalid-fixture-key'));
            return true;
          });
        }
        await format.open({...args,password});
        assert.equal((await format.project(id,{})).wordPackage.identity,'document');
        assert.deepEqual(await format.serialize(id,true),fixture(name));
      } finally { await format.release() }
    }
    const s=load(signed);
    assert.equal(signature(s).status,'integrity-valid');
    assert.throws(()=>s.plan(change),/digitally signed/u);
    assert.throws(()=>s.apply(change),/digitally signed/u);
    assert.equal(s.state().dirty,false);
    assert.deepEqual(s.save(),fixture(signed));
    edit(s,{kind:'document.removeDigitalSignatures'});
    assert.equal(pkg(s).signatures.length,0);
    assert.equal(s.undo(),true);
    assert.equal(signature(s).status,'integrity-valid');
    assert.equal(s.redo(),true);
    const bytes=s.save();
    s.close();
    const cold=open('unsigned-copy.docx',bytes);
    assert.equal(pkg(cold).signatures.length,0);
    assert.equal(pkg(cold).signatureOrigins.length,0);
    cold.close();
    assert.equal(signature(load(signed)).status,'integrity-valid');
  } finally { engine.unsubscribe(log) }
  const captured=JSON.stringify(observed);
  for(const value of [password,'invalid-fixture-key']) assert.ok(!captured.includes(value));
  assert.ok(observed.length>0);
  writeFileSync(join(output,'access-status.json'),JSON.stringify({encrypted:encrypted.length,
    original:'integrity-valid',explicitCopy:'signatures-removed',eventsChecked:observed.length}));
});
