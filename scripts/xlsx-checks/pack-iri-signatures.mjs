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
import { createHash, generateKeyPairSync, sign, X509Certificate } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { test } from 'node:test';
import { unzipSync, zipSync } from 'fflate';

import { documentCheck, installed } from '../document-check.mjs';
import { createXlsxDocumentSession, createEmptyXlsxDocumentSession } from '../xlsx-session.mjs';
const { composePackIri, equivalentPackIris, parsePackIri, resolvePackReference, resolveOoxmlInternalRelationshipTarget: internal } =
  await installed('document/dist/opc/ooxml/packageModel.js');
const { inspectOoxmlDigitalSignatures, relationshipTransform, removeOoxmlDigitalSignatures } =
  await installed('document/dist/opc/ooxml/digitalSignatures.js');
const { updateOoxmlRelationships } = await installed('document/dist/opc/ooxml/relationships.js');

const { fixtures } = documentCheck('xlsx', 'pack-iri-signatures');
const signed = readFileSync(resolve(fixtures, 'xlsx-37-signed-intake-custody.xlsx'));
const original = new Map(Object.entries(unzipSync(signed)));
const open = bytes => createXlsxDocumentSession('case.xlsx', bytes, { preview: false });
const zip = parts => Buffer.from(zipSync(Object.fromEntries(parts)));
const txt = bytes => Buffer.from(bytes).toString();
const put = (parts, path, from, to) => {
  const xml = txt(parts.get(path));
  assert.ok(xml.includes(from), from);
  parts.set(path, Buffer.from(xml.replace(from, to)));
  return parts;
};
const root = '_rels/.rels', book = 'xl/workbook.xml', rels = 'xl/_rels/workbook.xml.rels';
const sheet = 'xl/worksheets/sheet1.xml', sheetRels = 'xl/worksheets/_rels/sheet1.xml.rels';
const types = '[Content_Types].xml';
const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const relationships = 'http://schemas.openxmlformats.org/package/2006/relationships';
const relation = (id, target, type = 'urn:local', mode = 'Internal') =>
  `<Relationship Id="${id}" Target="${target}" Type="${type}" TargetMode="${mode}"/>`;
const links = (...list) => Buffer.from(`<Relationships xmlns="${relationships}">${list.join('')}</Relationships>`);
const change = { kind: 'sheet.setCell', sheet: 'workbook:sheet:1', cell: 'B5', value: 56 };
const checkB5 = session => assert.equal(String(session.readWorkbookView({ view: 'xlsx-agent-ast',
  selector: { scope: 'cell', sheetId: change.sheet, cell: 'B5' } }).xlsx.cell.value), '56');

test('S-06 §6.3 reproduces the published Pack IRI, distinguishes package, part, query and fragment', () => {
  const base = 'http://www.my.com/packages.aspx?my.package';
  const pack = 'pack://http%3c,,www.my.com,packages.aspx%3fmy.package';
  assert.equal(composePackIri(base + '#old', '/a/foo.xml'), pack + '/a/foo.xml');
  assert.deepEqual(parsePackIri(pack + '/a/foo.xml?v=3#here'),
    { packageIri: base, part: '/a/foo.xml', query: 'v=3', fragment: 'here' });
  assert.ok(equivalentPackIris(pack, pack + '/'));
  assert.ok(equivalentPackIris(pack + '/a/foo.xml', 'PACK://http%3A,,WWW.MY.COM%3A80,packages.aspx%3fmy.package/A/FOO.xml?q#x'));
  assert.ok(!equivalentPackIris(pack, pack + '/a.xml'));
  assert.ok(!equivalentPackIris(pack, pack + '-other'));
  const resource = 'https://user:key@host/a,b/%23/文档.xlsx?x=y';
  assert.equal(parsePackIri(composePackIri(resource, '/a/数据.xml')).packageIri, resource);
  for (const suffix of ['/a/%41.xml', '/a/../b.xml', '/a//b.xml', '/%2e%2E/b.xml', '/a%2fb.xml', '/bad%zz', '/a.', '/a#x#y']) {
    assert.throws(() => parsePackIri(pack + suffix));
  }
  for (const uri of ['pack://nonscheme/a.xml', 'pack://pack%3c,,file%253c,,,x/a.xml', 'pack://file:,,,x/a.xml']) {
    assert.throws(() => parsePackIri(uri));
  }
});

test('S-06 §6.4–5 resolves from source parts, never from their .rels directories', () => {
  const base = 'https://example.org/work/年度.xlsx';
  for (const [source, target] of [['', 'xl/media/a.png'], [sheet, '../media/a.png'], ['xl/drawings/d1.xml', './x/../../media/a.png'],
    [book, '/xl/media/a.png'], [book, 'media/a.png?cache=3#view']]) {
    const uri = resolvePackReference(base, source, target, 'Internal');
    assert.equal(parsePackIri(uri).part, '/xl/media/a.png');
  }
  assert.equal(resolvePackReference(base, sheet, '../doc.xlsx#B4', 'External'), 'https://example.org/doc.xlsx#B4');
  assert.equal(internal(sheet, '#A1', office + 'hyperlink'), sheet + '#A1');
  for (const target of ['pack://file%3c,,,x/a.xml','//host/a.xml','../../../x', '../bad%2Fname', '../a//b', 'a#b#c']) {
    assert.throws(() => internal(sheet, target));
  }
  for (const [source, role] of [['','officeDocument'], [sheet,'drawing'], [book,'worksheet'], ['','hyperlink']]) {
    assert.throws(() => internal(source, '/a.xml#A1', office + role), /fragment/);
  }
});

test('S-06 package model, AST edit, compile, reopen and cleanup preserve URI spelling and fragment scope', () => {
  const parts = new Map(Object.entries(unzipSync(createEmptyXlsxDocumentSession('path.xlsx', { preview: false }).serialize())));
  put(parts, root, 'Target="xl/workbook.xml"', 'Target="/XL/workbook.xml?q"');
  put(parts, rels, 'Target="worksheets/sheet1.xml"', 'Target="./worksheets/sheet1.xml?raw"');
  const drawing = 'xl/drawings/d1.xml', media = 'xl/media/a.xml';
  parts.set(sheetRels, links(relation('local', '#A1', office + 'hyperlink'), relation('toDrawing', '../drawings/d1.xml'),
    relation('outside', '../年度.xlsx#sheet1!B4', office + 'hyperlink', 'External'),
    relation('pack', 'pack://file%3c,,,book.xlsx/xl/media/a.xml#mark', 'urn:external', 'External'),
    relation('bad', 'pack://wrong/xl/workbook.xml', 'urn:external', 'External'),
    relation('fromSheet', '../media/a.xml?edition=1')));
  parts.set(drawing, Buffer.from('<drawing/>'));
  parts.set(media, Buffer.from('<private/>'));
  parts.set('xl/drawings/_rels/d1.xml.rels', links(relation('fromDrawing','../MEDIA/a.xml')));
  assert.equal(updateOoxmlRelationships(parts, drawing, { cleanupDangling: true }).changed, false);
  const session = open(zip(parts));
  session.apply(change);
  const { bytes } = session.compile({ mode:'full' });
  const after = open(bytes);
  checkB5(after);
  for (const ast of [session.ast(), after.ast()]) {
    const byId = id => ast.source.relationships.find(row => row.id === id);
    for (const key of ['fromSheet','fromDrawing']) assert.equal(byId(key).resolved, media);
    assert.equal(byId('local').resolved, sheet + '#A1');
    assert.equal(byId('outside').issue, undefined);
    assert.equal(byId('pack').issue, undefined);
    assert.equal(byId('bad').issue, 'invalid-uri');
  }
  const reopened = unzipSync(bytes);
  for (const path of [root, rels, sheetRels, drawing, media]) assert.equal(txt(reopened[path]), txt(parts.get(path)));
  put(parts, rels, '?raw', '#invalid');
  assert.throws(() => open(zip(parts)), /fragment/);
});

const origin = '_xmlsignatures/origin.sigs', signature = '_xmlsignatures/sig1.xml', cert = '_xmlsignatures/survey-key.cer';
const sigRels = '_xmlsignatures/_rels/sig1.xml.rels';
const inspect = parts => inspectOoxmlDigitalSignatures(parts).signatures[0];
const edit = (...args) => put(new Map(original), ...args);

test('S-12 signature anatomy, reference coverage, unrelated changes, availability and trust', () => {
  const evidence = inspect(original);
  assert.equal(evidence.status, 'integrity-valid');
  assert.deepEqual([evidence.origin, evidence.part], [origin, signature]);
  assert.deepEqual(evidence.certificates.map(item => item.validation), ['untrusted', 'unavailable']);
  assert.deepEqual(evidence.coverage.map(ref => [ref.part,ref.status]), [[sheet,'match'], [rels,'match']]);
  assert.equal(inspect(edit('xl/worksheets/sheet2.xml', 'INTAKE FIELD NOTES', 'Edited notes')).status, 'integrity-valid');
  assert.equal(inspect(edit(rels, '/xl/theme/theme1.xml', 'theme/theme1.xml')).status, 'integrity-valid');
  assert.equal(inspect(edit(types, 'application/vnd.openxmlformats-package.relationships+xml',
    'APPLICATION/VND.OPENXMLFORMATS-PACKAGE.RELATIONSHIPS+XML')).status, 'integrity-valid');
  for (const [part, from, to, which] of [[sheet, 'Tide gauge','Sensor 41',0],
    [rels, '/xl/styles.xml','styles.xml',1], [rels, '/xl/worksheets/sheet1.xml','worksheets/sheet1.xml',1],
    [types, 'spreadsheetml.worksheet+xml','spreadsheetml.wrong+xml',0]]) {
    const changed = inspect(edit(part, from, to));
    assert.equal(changed.status, 'invalid');
    assert.equal(changed.coverage[which].status, 'mismatch');
    assert.equal(changed.coverage[1-which].status, 'match');
  }
  const noCert = new Map(original);
  noCert.delete(cert);
  assert.equal(inspect(noCert).status, 'unavailable');
  assert.deepEqual(inspect(noCert).coverage.map(row => row.status), ['match','match']);
  const noOrigin = new Map(original);
  noOrigin.delete(origin);
  assert.equal(inspect(noOrigin).status, 'unavailable');
  assert.equal(inspect(new Map(original).set(origin, Buffer.from('extra'))).reason, 'invalid-origin');
  assert.equal(inspect(edit(types, 'digital-signature-certificate', 'other')).reason, 'invalid-certificate-part');
  assert.equal(inspect(edit(signature, '?ContentType=', '#frag?ContentType=')).coverage[0].status, 'mismatch');
  assert.equal(inspect(edit(signature, '</ds:Signature>', '<ds:Object Id="idPackageObject"/></ds:Signature>')).reason, 'invalid-package-object');
  const wrong = edit(sigRels, /Target="[^"]+"/u.exec(txt(original.get(sigRels)))[0], 'Target="/xl/worksheets/sheet1.xml"');
  assert.throws(() => removeOoxmlDigitalSignatures(wrong), /Wrong signature part type/);
  assert.deepEqual(wrong.get(sheet), original.get(sheet));
});

test('S-12 §10.6 relationship selector matching ignores ASCII case, output preserves exact sort, escaping and mode', () => {
  const xml = `<r:Relationships xmlns:r="${relationships}" xmlns:q="urn:discard">
    <r:Relationship Type="urn:TEST" Target="https://example.org/?a=1&amp;b=2" TargetMode="External" Id="z"/>
    <r:Relationship Type="urn:omit" Target="none" Id="B"/>
    <r:Relationship Type="urn:ref" Id="Z2" Target="some.xml"/>
    <r:Relationship Type="urn:ref" Id="Z10" Target="other.xml"/></r:Relationships>`;
  assert.equal(relationshipTransform(xml, ['z2','z10'], ['URN:test']),
    `<Relationships xmlns="${relationships}">` +
    '<Relationship Id="Z10" Target="other.xml" TargetMode="Internal" Type="urn:ref"></Relationship>' +
    '<Relationship Id="Z2" Target="some.xml" TargetMode="Internal" Type="urn:ref"></Relationship>' +
    '<Relationship Id="z" Target="https://example.org/?a=1&amp;b=2" TargetMode="External" Type="urn:TEST"></Relationship></Relationships>');
});

// Independent issuer. Build already-canonical XML and the expected transformed bytes explicitly.
// Only the public certificate is stored in the in-memory workbook. No keys are written to disk.
const ds = 'http://www.w3.org/2000/09/xmldsig#', md = 'http://schemas.openxmlformats.org/package/2006/digital-signature';
const c14n = 'http://www.w3.org/TR/2001/REC-xml-c14n-20010315';
const digestUris = { sha256:'http://www.w3.org/2001/04/xmlenc#sha256',
  sha384:'http://www.w3.org/2001/04/xmldsig-more#sha384', sha512:'http://www.w3.org/2001/04/xmlenc#sha512' };
function issue(family, hash, namedCurve) {
  const { privateKey } = family === 'rsa' ? generateKeyPairSync('rsa', { modulusLength: 2048 })
    : generateKeyPairSync('ec', { namedCurve });
  const certificate = new X509Certificate(execFileSync('openssl',
    ['req','-x509','-new','-key','/dev/stdin','-subj','/CN=Local OPC regression','-days','1'],
    { input: privateKey.export({ type: 'pkcs8', format:'pem' }) }));
  const digest = content => `<DigestMethod Algorithm="${digestUris[hash]}"></DigestMethod><DigestValue>` +
    createHash(hash).update(content).digest('base64') + '</DigestValue>';
  const canonical = xml => xml.replace('>', ` xmlns="${ds}">`);
  const selected = `<Relationships xmlns="${relationships}"><Relationship Id="R740fa3381ab345f5" Target="/xl/styles.xml" TargetMode="Internal" Type="${office}styles"></Relationship></Relationships>`;
  const object = `<Object Id="idPackageObject"><Manifest><Reference URI="/${rels}?ContentType=application/vnd.openxmlformats-package.relationships+xml">` +
    '<Transforms><Transform Algorithm="http://schemas.openxmlformats.org/package/2006/RelationshipTransform">' +
    `<m:RelationshipReference xmlns:m="${md}" SourceId="r740fa3381ab345f5"></m:RelationshipReference></Transform>` +
    `<Transform Algorithm="${c14n}"></Transform></Transforms>${digest(selected)}</Reference></Manifest>` +
    '<SignatureProperties><SignatureProperty Id="idSignatureTime" Target="#signature">' +
    `<m:SignatureTime xmlns:m="${md}"><m:Format>YYYY-MM-DD</m:Format><m:Value>2026-12-15</m:Value></m:SignatureTime>` +
    '</SignatureProperty></SignatureProperties></Object>';
  const info = `<SignedInfo><CanonicalizationMethod Algorithm="${c14n}"></CanonicalizationMethod>` +
    `<SignatureMethod Algorithm="http://www.w3.org/2001/04/xmldsig-more#${family}-${hash}"></SignatureMethod>` +
    '<Reference URI="#idPackageObject">' + digest(object.replace('<Object ', `<Object xmlns="${ds}" `)) + '</Reference></SignedInfo>';
  const value = sign(hash, Buffer.from(canonical(info)), { key: privateKey, dsaEncoding:'ieee-p1363' });
  const xml = `<Signature xmlns="${ds}" Id="signature">${info}<SignatureValue>${value.toString('base64')}</SignatureValue>` +
    '<KeyInfo><X509Data><X509Certificate>' + certificate.raw.toString('base64') + '</X509Certificate></X509Data></KeyInfo>' +
    object + '</Signature>';
  return new Map(original).set(signature, Buffer.from(xml));
}
for (const [hash, curve] of [['sha256','prime256v1'],['sha384','secp384r1'],['sha512','secp521r1']]) {
  for (const family of ['rsa', 'ecdsa']) test('S-12 §10.9 ' + family + '-' + hash, () => {
    const generated = issue(family, hash, curve);
    const evidence = inspect(generated);
    assert.equal(evidence.coverage[0].status, 'match');
    assert.equal(evidence.status, 'integrity-valid');
    assert.equal(inspect(put(new Map(generated), rels, '/xl/styles.xml', 'styles.xml')).status, 'invalid');
    assert.equal(inspect(put(new Map(generated), signature, '2026-12-15','2026-12-16')).status, 'invalid');
    const wrong = put(new Map(generated), signature, /<X509Certificate>[^<]+/u.exec(txt(generated.get(signature)))[0],
      '<X509Certificate>' + Buffer.from(original.get(cert)).toString('base64'));
    assert.equal(inspect(wrong).status, 'invalid');
  });
}

test('C-117 AST guard, explicit removal, undo, redo and independent editable copy with no signature residue', () => {
  const session = open(signed);
  const protectedState = () => {
    assert.deepEqual(session.ast().source.signatureParts, [signature]);
    assert.ok(signed.equals(session.serialize()));
    assert.throws(() => session.compile({ mode:'full' }), /digital signatures/);
    assert.throws(() => session.apply(change), /digitally signed.*read-only/);
  };
  protectedState();
  session.apply({ kind:'document.removeDigitalSignatures' });
  assert.equal(session.ast().source.signatureParts.length, 0);
  session.undo();
  protectedState();
  session.redo();
  session.apply(change);
  const { bytes } = session.compile({ mode:'full' });
  const reopened = open(bytes);
  checkB5(reopened);
  assert.deepEqual(reopened.ast().source.signatureParts, []);
  const parts = new Map(Object.entries(unzipSync(bytes)));
  assert.deepEqual(inspectOoxmlDigitalSignatures(parts), { origins: [], signatures: [] });
  for (const [part, data] of parts) {
    assert.ok(!part.startsWith('_xmlsignatures/'));
    if (part === types || part.endsWith('.rels')) assert.doesNotMatch(txt(data), /digital-signature|_xmlsignatures/iu);
  }
  const records = source => source.ast().source.relationships.filter(row => row.part === rels)
    .map(({ id, type, target, mode }) => ({ id, type, target, mode }));
  assert.deepEqual(records(reopened), records(open(signed)));
  assert.equal(inspect(original).status, 'integrity-valid');
});
