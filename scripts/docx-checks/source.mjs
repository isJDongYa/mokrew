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
import { readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { test } from 'node:test';
import { zipSync, unzipSync } from 'fflate';

const checkFiles = documentCheck('docx', 'source');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { findOoxmlElements, getOoxmlAttribute, parseOoxmlXml, processMarkupCompatibility, SUPPORTED_DOCX_NAMESPACES } = await installed('document/dist/opc/ooxml/index.js');

const source = checkFiles.root;
const output = checkFiles.output;

const folder = join(source, '__echoink_document_fixtures__', 'docx');
const main = 'manuscript/pages/field-ledger.xml';
const rel = 'manuscript/pages/_rels/field-ledger.xml.rels';
const typesPart = '[Content_Types].xml';
const documentMime = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';
const stylesMime = 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml';
const wordNamespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const w14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const heritage = 'urn:river-works:ledger:heritage';
const address = 'https://Example.org/Inspection%20Notes?gate=04&station=NW#Approval';
const title = 'North Weir | Field Ledger';
const approved = 'Approved gate datum: 4.72 m';
const fallback = 'Release desk: river control, channel 16.';
const processContent = 'Readings checked against pier benchmark D4.';
const handover = 'Shift handover: maintain the current downstream setting until 06:30.';
const calibrationTitle = 'Intake 04 | Typography and Log';
const fixturePath = sample => typeof sample === 'number'
  ? join(folder, readdirSync(folder).find(name => name.startsWith('docx-' + String(sample).padStart(2, '0') + '-')))
  : join(source, '__echoink_docx_e2e__', sample + '.docx');
const word = session => session.ast().word;
const paragraphs = session => word(session).blocks.filter(block => block.type === 'paragraph');
const paragraph = (session, text) => {
  const found = paragraphs(session).find(block => block.text.startsWith(text));
  assert.ok(found, 'Missing paragraph: ' + text);
  return found;
};
const part = (session, path) => session.readPart(path).toString();
const relations = (session, sourcePart) => session.ast().container.relationshipSets.find(set => set.sourcePart === sourcePart);
const relationship = (session, sourcePart, id) => relations(session, sourcePart).relationships.find(item => item.id === id);

const roundTrips = new Map();
function roundTrip(index, label, command) {
  if (roundTrips.has(index)) return roundTrips.get(index);
  const path = fixturePath(index);
  const input = readFileSync(path);
  const original = open(basename(path), input);
  assert.deepEqual(original.serialize(), input);
  const changed = open(basename(path), input);
  const target = paragraph(changed, label);
  const result = changed.apply(command ? command(changed, target) : {
    kind: 'word.setRunFormat', paragraphId: target.id, startOffset: 0, endOffset: 3, format: { color: '#17311F' },
  });
  assert.ok(result.changedParts.length);
  assert.ok(result.changedNodeIds.length);
  assert.ok(changed.undo());
  assert.deepEqual(changed.serialize(), input);
  assert.ok(changed.redo());
  const saved = changed.serialize();
  const reopened = open(basename(path), saved);
  assert.equal(reopened.state().dirty, false);
  if (!command) assert.equal(paragraph(reopened, label).runs[0].color, '#17311F');
  assert.deepEqual(readFileSync(path), input);
  writeFileSync(join(output, 'source-roundtrip-' + basename(path)), saved);
  const states = { original, reopened, input, saved };
  roundTrips.set(index, states);
  return states;
}
const ledger = () => roundTrip(36, approved);
const strict = () => roundTrip(37, 'Inspection window');
const typography = () => roundTrip(38, calibrationTitle);
function checks(states, cases) {
  for (const [id, label, assertion] of cases) test('DOCX-' + id + ' ' + label, () => {
    const { original, reopened } = states();
    assertion(original);
    assertion(reopened);
  });
}
function variant(revise) {
  const entries = unzipSync(ledger().input);
  const replace = (path, before, after) => {
    const xml = Buffer.from(entries[path]).toString();
    assert.ok(xml.includes(before), 'Missing mutation anchor ' + before);
    entries[path] = Buffer.from(xml.replace(before, after));
  };
  revise(entries, replace);
  return zipSync(entries);
}
function rejects(id, label, revise, diagnostic) {
  test('DOCX-' + id + ' ' + label, () => {
    const { reopened } = ledger();
    assert.equal(paragraph(reopened, approved).text, approved);
    assert.throws(() => open('rejected.docx', variant(revise)), diagnostic);
  });
}

test('DOCX-P001 recognize ZIP input and reject unrelated bytes', () => {
  const { input, reopened } = ledger();
  assert.deepEqual([...input.subarray(0, 4)], [0x50, 0x4b, 3, 4]);
  assert.equal(paragraph(reopened, title).text, title);
  assert.throws(() => open('not-a-document.docx', Buffer.from('<w:document>')), /zip/i);
});
test('DOCX-P002 the main content type determines Word identity', () => {
  for (const session of [ledger().original, ledger().reopened]) assert.equal(session.ast().container.contentType, documentMime);
  const notWord = variant((_, replace) => replace(typesPart, documentMime, 'application/xml'));
  assert.throws(() => open('wrong-identity.docx', notWord), /DOCX.*main part content type.*application\/xml/u);
});

checks(ledger, [
  ['P004', 'follow the package relationship to the relocated document', session => {
    assert.equal(session.ast().container.documentPart, main);
    assert.equal(paragraph(session, title).runs[0].fontSize, 24);
  }],
  ['P005', 'use the extension default for a part without an override', session => {
    const { parts } = session.ast().container;
    assert.equal(parts.find(item => item.path === 'ledger/preflight.png').contentType, 'image/png');
    assert.equal(parts.find(item => item.path === 'ledger/scan-index.bin').contentType, 'application/octet-stream');
  }],
  ['P006', 'override XML defaults with the declared part-specific type', session => {
    const { parts, contentTypes } = session.ast().container;
    assert.equal(contentTypes.defaults.xml, 'application/xml');
    assert.equal(parts.find(item => item.path === main).contentType, documentMime);
    assert.equal(parts.find(item => item.path.endsWith('/ledger-styles.xml')).contentType, stylesMime);
  }],
  ['P007', 'resolve relative relationships from the source part directory', session => {
    assert.equal(relationship(session, main, 'rSheet').resolvedTarget, 'manuscript/assets/ledger-styles.xml');
    assert.equal(paragraph(session, title).runs[0].color, '#145361');
  }],
  ['P008', 'keep the exact original external target in projection and source', session => {
    assert.equal(relationship(session, main, 'rProcedure').target, address);
    assert.equal(paragraph(session, 'Procedure').runs.find(run => run.href).href, address);
    assert.match(part(session, rel), /Example\.org\/Inspection%20Notes\?gate=04&amp;station=NW#Approval/u);
  }],
  ['P009', 'project the document fragment separately from the part target', session => {
    const included = relationship(session, main, 'rRegister');
    assert.equal(included.fragment, 'reviewed');
    assert.equal(included.resolvedTarget, 'ledger/register.xml#reviewed');
    assert.ok(session.readPart('ledger/register.xml'));
  }],
  ['P012', 'locate the source of an unresolved internal target', session => {
    const [{ sourceSpan, ...reference }] = session.preview().wordPackage.missingTargets;
    assert.deepEqual(reference, { part: rel, id: 'rSlip', target: '../assets/dated-slip.xml' });
    const source = session.readPart(rel).toString();
    assert.match(source.slice(sourceSpan.start, sourceSpan.end), /^<Relationship\b[^>]*\bId="rSlip"[^>]*Target="\.\.\/assets\/dated-slip\.xml"[^>]*\/>$/u);
  }],
  ['P014', 'classify Transitional separately from Strict', session => {
    assert.equal(session.preview().wordPackage.schemaFamily, 'transitional');
    assert.match(part(session, main), new RegExp(wordNamespace));
  }],
  ['P015', 'choose a supported namespace combination without viewing retired markup', session => {
    assert.equal(paragraph(session, approved).text, approved);
    assert.ok(paragraphs(session).every(block => !block.text.includes('Retired callout')));
  }],
  ['P016', 'render the fallback when no Choice is supported', session => {
    assert.equal(paragraph(session, fallback).text, fallback);
    assert.ok(paragraphs(session).every(block => !block.text.includes('Superseded service line')));
  }],
  ['P018', 'inherit the ignorable namespace through the body', session => {
    assert.match(part(session, main), /<old:skip>/u);
    assert.ok(paragraphs(session).every(block => !block.text.includes('unapproved')));
    assert.equal(paragraph(session, handover).text, handover);
  }],
  ['P019', 'apply inherited ProcessContent when an alias uses the same URI', session => {
    assert.match(part(session, main), /<alias:envelope xmlns:alias="urn:river-works:ledger:heritage">/u);
    assert.equal(paragraph(session, processContent).text, processContent);
  }],
  ['P020', 'retain the historical source element named by PreserveElements', session => {
    assert.match(part(session, main), /mc:PreserveElements="old:record"/u);
    assert.match(part(session, main), /<old:record code="NW-04">/u);
  }],
  ['P021', 'retain the qualified PreserveAttributes value on the edited node', session => {
    const { start, end } = paragraph(session, approved).meta.sourceAnchor.sourceSpan;
    const xml = part(session, main).slice(start, end);
    assert.match(xml, /old:grade="A"/u);
    assert.match(part(session, main), /mc:PreserveAttributes="old:grade"/u);
  }],
  ['P022', 'retain the native inactive branches when editing the selected branch', session => {
    for (const old of ['Retired callout', 'Later gate datum', 'Fallback datum', 'Superseded service line']) {
      const captured = xml => xml.match(new RegExp('<w:p[^>]*>(?:(?!<w:p\\b)[\\s\\S])*?' + old + '[^<]*</w:t></w:r></w:p>'))?.[0];
      const original = captured(part(ledger().original, main));
      assert.ok(original, old);
      assert.equal(captured(part(session, main)), original);
    }
  }],
  ['P032', 'distinguish default and named internal modes from external targets', session => {
    assert.equal(relationship(session, main, 'rProcedure').targetMode, 'External');
    assert.equal(relationship(session, main, 'rSheet').targetMode, 'Internal');
    assert.equal(relationship(session, '', 'rAuthority').targetMode, 'Internal');
  }],
  ['P034', 'read package-to-part relationships separately from source part relationships', session => {
    assert.equal(relations(session, '').relationshipPart, '_rels/.rels');
    assert.equal(relationship(session, '', 'rAuthority').resolvedTarget, main);
  }],
  ['P035', 'read relationships owned by the nested document part', session => {
    assert.equal(relations(session, main).relationshipPart, rel);
    assert.equal(relationship(session, main, 'rSheet').resolvedTarget, 'manuscript/assets/ledger-styles.xml');
    assert.equal(relationship(session, '', 'rSheet'), undefined);
  }],
  ['P036', 'retain the physically present orphan part unchanged', session => {
    const path = 'ledger/scan-index.bin';
    assert.ok(!session.ast().container.relationshipSets.flatMap(set => set.relationships).some(item => item.resolvedTarget === path));
    assert.equal(session.readPart(path).toString('hex'), '9910aa84007d322f80e17bea3406');
  }],
  ['P043', 'scope core properties to their qualified namespaces', session => {
    assert.equal(session.preview().wordPackage.properties.core.title, 'North Weir Field Ledger');
    assert.ok(!Object.values(session.preview().wordPackage.properties.core).includes('Unqualified collision'));
  }],
  ['P051', 'retain unknown attributes through compatibility processing and isolate them from native formatting', session => {
    const projected = processMarkupCompatibility(parseOoxmlXml(part(session, main), main), SUPPORTED_DOCX_NAMESPACES);
    const surviving = findOoxmlElements(projected, wordNamespace, 'p').find(node => getOoxmlAttribute(node, heritage, 'grade') === 'A');
    assert.ok(surviving);
    assert.equal(getOoxmlAttribute(surviving, heritage, 'temporary'), undefined);
    assert.match(part(session, main), /old:temporary="retire"/u);
  }],
  ['P052', 'record every Choice requirement with support assessed in its local scope', session => {
    assert.deepEqual(word(session).compatibility.alternateContent[0].choices.map(choice => choice.requires.map(item => item.prefix)), [['legacy'], ['feature', 'w14'], ['w14']]);
  }],
  ['P056', 'identify the OPC thumbnail role by its relationship type', session => {
    assert.equal(relationship(session, '', 'rThumbnail').type, 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail');
    assert.deepEqual(session.ast().container.specialParts.thumbnails, ['ledger/preflight.png']);
  }],
  ['P058', 'resolve compatibility prefixes to their namespace URI at the declaration', session => {
    assert.deepEqual(word(session).compatibility.alternateContent[0].choices[1].requires, [
      { prefix: 'feature', namespace: wordNamespace }, { prefix: 'w14', namespace: w14 },
    ]);
  }],
  ['P059', 'take the first compatible choice when more than one is supported', session => {
    const decision = word(session).compatibility.alternateContent[0];
    assert.deepEqual(decision.choices.map(choice => choice.supported), [false, true, true]);
    assert.equal(decision.selected, 1);
    assert.ok(paragraphs(session).every(block => !block.text.includes('secondary choice')));
  }],
  ['P061', 'round-trip the nested markup of an unknown application extension', session => {
    assert.match(part(session, main), /<old:record code="NW-04"><old:detail sequence="2">Serial proof 489-C<\/old:detail><\/old:record>/u);
  }],
  ['P064', 'associate each declared source component with its content type', session => {
    assert.deepEqual(Object.fromEntries(session.ast().container.parts.map(({ path, contentType }) => [path, contentType])), {
      [typesPart]: 'application/xml', '_rels/.rels': 'application/vnd.openxmlformats-package.relationships+xml',
      [main]: documentMime, [rel]: 'application/vnd.openxmlformats-package.relationships+xml',
      'manuscript/assets/ledger-styles.xml': stylesMime,
      'ledger/description.xml': 'application/vnd.openxmlformats-package.core-properties+xml',
      'ledger/production.xml': 'application/vnd.openxmlformats-officedocument.extended-properties+xml',
      'ledger/register.xml': 'application/vnd.openxmlformats-officedocument.custom-properties+xml',
      'ledger/preflight.png': 'image/png', 'ledger/scan-index.bin': 'application/octet-stream',
    });
  }],
  ['P065', 'locate a paragraph by its actual source range in the relocated XML part', session => {
    const anchor = paragraph(session, approved).meta.sourceAnchor;
    assert.equal(anchor.locator, main);
    const raw = part(session, anchor.locator).slice(anchor.sourceSpan.start, anchor.sourceSpan.end);
    assert.match(raw, /^<w:p\b[\s\S]*old:grade="A"[\s\S]*4\.72 m[\s\S]*<\/w:p>$/u);
  }],
  ['P066', 'keep a usable stable ID for a selected branch without an authored ID', session => {
    assert.equal(paragraph(session, approved).id, 'word:para:E0000003');
    assert.equal(paragraph(session, processContent).id, 'word:para:E0000007');
    assert.equal(paragraph(session, fallback).id, 'word:para:E0000009');
  }],
  ['P067', 'preserve the sibling order of unfamiliar elements', session => {
    const xml = part(session, main);
    const before = xml.indexOf('<old:skip>');
    const between = xml.indexOf('<alias:envelope');
    const after = xml.indexOf('<old:record');
    assert.ok(before > 0 && before < between && between < after);
  }],
  ['P068', 'preserve unsupported attribute values and their namespace binding', session => {
    assert.match(part(session, main), new RegExp('xmlns:old="' + heritage + '"'));
    assert.match(part(session, main), /old:temporary="retire"/u);
  }],
  ['P069', 'open real title, author, subject and timestamp properties', session => {
    assert.deepEqual(session.preview().wordPackage.properties.core, {
      title: 'North Weir Field Ledger', creator: 'River Works', subject: 'Gate acceptance readings', keywords: 'north weir; datum',
      created: '2025-01-20T14:15:00Z', modified: '2025-01-22T09:40:00Z',
    });
  }],
  ['P070', 'read extended numeric and logical properties', session => {
    assert.deepEqual(session.preview().wordPackage.properties.extended, { Application: 'River Operations Desk', Pages: 1, Words: 47, ScaleCrop: false });
  }],
  ['P071', 'retain typed custom property values and dates', session => {
    assert.deepEqual(session.preview().wordPackage.properties.custom.map(({ name, valueType, value }) => [name, valueType, value]),
      [['Report', 'lpwstr', 'NW-04 Gate Datum'], ['Gate', 'i4', 4], ['Released', 'bool', true], ['Reviewed', 'filetime', '2025-01-22T09:30:00Z']]);
  }],
  ['P072', 'resolve and read the real thumbnail PNG from a non-default path', session => {
    const [thumbnail] = session.preview().wordPackage.thumbnails;
    assert.equal(thumbnail, 'ledger/preflight.png');
    const bytes = session.readPart(thumbnail);
    assert.deepEqual([...bytes.subarray(0, 8)], [137, 80, 78, 71, 13, 10, 26, 10]);
    assert.equal(bytes.readUInt32BE(16), 160);
    assert.equal(bytes.readUInt32BE(20), 96);
  }],
  ['P083', 'keep every byte of uninterpreted binary content during a text edit', session => {
    assert.deepEqual(session.readPart('ledger/scan-index.bin'), ledger().original.readPart('ledger/scan-index.bin'));
  }],
]);

checks(strict, [
  ['P013', 'preserve the Strict main and relationship namespaces after a native edit', session => {
    assert.equal(session.preview().wordPackage.schemaFamily, 'strict');
    assert.equal(relations(session, 'brief.xml').relationshipPart, '_rels/brief.xml.rels');
    assert.match(part(session, 'brief.xml'), /http:\/\/purl\.oclc\.org\/ooxml\/wordprocessingml\/main/u);
    assert.equal(paragraph(session, 'Safety desk').runs.find(run => run.href).href, 'https://example.org/canal#service');
  }],
  ['P033', 'derive relationship part names for a root-level source', session => {
    assert.equal(relations(session, 'brief.xml').relationshipPart, '_rels/brief.xml.rels');
    assert.throws(() => open('bad-relname.docx', variant(entries => {
      entries['ledger/unreserved.rels'] = entries[rel];
    })), /Invalid OPC relationship part name: ledger\/unreserved\.rels/u);
  }],
]);

rejects('P010', 'refuse a relationship that escapes the ZIP root', (_, replace) =>
  replace(rel, '../assets/ledger-styles.xml', '../../../../outside.xml'), /Unsafe OPC relationship target/u);
rejects('P011', 'report both copies of an equivalent duplicate part', entries => {
  entries['Ledger/Description.xml'] = entries['ledger/description.xml'];
}, /Duplicate OPC part[^\n]*ledger\/description\.xml and Ledger\/Description\.xml/u);
rejects('P017', 'report the unresolved MustUnderstand namespace and owning part', (_, replace) =>
  replace(main, 'mc:Ignorable=', 'mc:MustUnderstand="legacy" mc:Ignorable='), /field-ledger\.xml: MCE MustUnderstand namespace is unavailable: urn:river-works:ledger:pre-2010/u);
rejects('P027', 'disable external entity expansion in source XML', (_, replace) => {
  replace(main, '<w:document ', '<!DOCTYPE w:document [<!ENTITY external SYSTEM "file:///nonexistent-docx-entity">]><w:document ');
  replace(main, title, '&external;');
}, /undefined entity/iu);
test('DOCX-P029 validate separators and raw path segments before normalization', () => {
  for (const path of ['ledger/../scans/bad.bin', 'ledger//bad.bin', 'ledger/./bad.bin', 'ledger/bad.', 'ledger\\bad.bin']) {
    assert.throws(() => open('unsafe-name.docx', variant(entries => { entries[path] = new Uint8Array([1, 4, 7]); })), /Unsafe OPC part name/u);
  }
  assert.equal(paragraph(ledger().reopened, approved).text, approved);
});
test('DOCX-P030 distinguish legal escapes, malformed escapes, and encoded path separators', () => {
  const path = 'ledger/gate%20register.xml';
  const acceptable = variant(entries => { entries[path] = entries['ledger/description.xml']; });
  assert.match(part(open('encoded-part.docx', acceptable), path), /North Weir Field Ledger/u);
  for (const name of ['ledger/bad%2Fscan.xml', 'ledger/bad%ZZscan.xml', 'ledger/bad%5Cscan.xml']) {
    assert.throws(() => open('unsafe-escape.docx', variant(entries => { entries[name] = entries['ledger/description.xml']; })), /Unsafe OPC part name/u);
  }
  assert.equal(paragraph(ledger().reopened, approved).text, approved);
});
rejects('P031', 'expose repeated relationship IDs within the same source relationships', (_, replace) =>
  replace(rel, 'Id="rSlip"', 'Id="rSheet"'), /Duplicate relationship Id rSheet in manuscript\/pages\/_rels\/field-ledger\.xml\.rels/u);
test('DOCX-P041 detect duplicate Default extensions and distinguish equivalent from conflicting declarations', () => {
  const repeat = type => variant((_, replace) => replace(typesPart, '</Types>', '<Default Extension="XML" ContentType="' + type + '"/></Types>'));
  const identical = open('equivalent-defaults.docx', repeat('application/xml'));
  assert.deepEqual(identical.preview().wordPackage.contentTypeDiagnostics, [{ code: 'duplicate-default', extension: 'xml', contentType: 'application/xml' }]);
  assert.equal(paragraph(identical, approved).text, approved);
  assert.throws(() => open('conflicting-defaults.docx', repeat('application/octet-stream')), /Duplicate OPC Default content type: xml/u);
});
rejects('P042', 'reject a second Override for the same OPC entry', (_, replace) =>
  replace(typesPart, '</Types>', '<Override PartName="/' + main + '" ContentType="application/xml"/></Types>'), /Duplicate OPC Override content type/u);
rejects('P060', 'reject Fallback before Choice in AlternateContent', (_, replace) => {
  replace(main, '<mc:AlternateContent>', '<mc:AlternateContent><mc:Fallback><w:p/></mc:Fallback>');
}, /field-ledger\.xml: MCE AlternateContent must have Choice elements followed by at most one Fallback/u);

test('DOCX-P062 expose the unrecognized non-ignorable name in the diagnostic projection', () => {
  const bytes = variant((_, replace) => replace(main, '</w:body>', '<an:trace xmlns:an="urn:river-works:unregistered" an:state="issued"/></w:body>'));
  const session = open('unrecognized.docx', bytes);
  const diagnostic = { kind: 'attribute', namespace: 'urn:river-works:unregistered', localName: 'state' };
  assert.ok(word(session).compatibility.unrecognizedMarkup.some(item => JSON.stringify(item) === JSON.stringify(diagnostic)));
  assert.equal(paragraph(session, handover).text, handover);
});

function zipRecords(bytes) {
  const end = bytes.lastIndexOf(Buffer.from([0x50, 0x4b, 5, 6]));
  assert.ok(end > 0);
  let offset = bytes.readUInt32LE(end + 16);
  const records = new Map();
  for (let i = 0; i < bytes.readUInt16LE(end + 10); i++) {
    assert.equal(bytes.readUInt32LE(offset), 0x02014b50);
    const length = bytes.readUInt16LE(offset + 28);
    const name = bytes.toString('utf8', offset + 46, offset + 46 + length);
    records.set(name, { offset, method: bytes.readUInt16LE(offset + 10), local: bytes.readUInt32LE(offset + 42) });
    offset += 46 + length + bytes.readUInt16LE(offset + 30) + bytes.readUInt16LE(offset + 32);
  }
  return records;
}
test('DOCX-P026 diagnose the specific part whose expansion ratio exceeds the limit', () => {
  const bytes = Buffer.from(ledger().input);
  const { offset } = zipRecords(bytes).get(main);
  bytes.writeUInt32LE(1, offset + 20);
  bytes.writeUInt32LE(12_000, offset + 24);
  assert.throws(() => open('oversized.docx', bytes), /compression ratio limit exceeded for manuscript\/pages\/field-ledger\.xml/u);
  assert.equal(paragraph(ledger().reopened, handover).text, handover);
});
test('DOCX-P037 use the central directory rather than the local header size fields', () => {
  const bytes = Buffer.from(ledger().input);
  const { local } = zipRecords(bytes).get(main);
  bytes.writeUInt32LE(0, local + 18);
  bytes.writeUInt32LE(0, local + 22);
  assert.equal(paragraph(open('central-dir.docx', bytes), approved).text, paragraph(ledger().reopened, approved).text);
});
test('DOCX-P054 open compressed XML and a stored image in one physical ZIP', () => {
  const { original, reopened, input } = ledger();
  const records = zipRecords(input);
  assert.equal(records.get(main).method, 8);
  assert.equal(records.get('ledger/preflight.png').method, 0);
  assert.equal(paragraph(original, title).text, paragraph(reopened, title).text);
  assert.deepEqual(original.readPart('ledger/preflight.png'), reopened.readPart('ledger/preflight.png'));
});

test('a shared authored paragraph ID targets the active branch and leaves the retired branch untouched', () => {
  const bytes = variant((_, replace) => {
    replace(main, '<w:p><w:r><w:t xml:space="preserve">Retired callout', '<w:p w14:paraId="36100020"><w:r><w:t xml:space="preserve">Retired callout');
    replace(main, '<w:p old:grade="A"', '<w:p w14:paraId="36100020" old:grade="A"');
  });
  const session = open('compatibility-shared-id.docx', bytes);
  session.apply({ kind: 'word.setRunFormat', paragraphId: paragraph(session, approved).id, startOffset: 0, endOffset: 8, format: { bold: true } });
  const reopened = open('compatibility-shared-id.docx', session.serialize());
  assert.equal(paragraph(reopened, approved).runs[0].bold, true);
  assert.match(part(reopened, main), /<w:p w14:paraId="36100020"><w:r><w:t xml:space="preserve">Retired callout/u);
});

const run = (session, prefix, index = 0) => paragraph(session, prefix).runs[index];
const format = (session, prefix) => paragraph(session, prefix).paragraphFormat;
const breaks = (session, prefix) => paragraph(session, prefix).runs.find(item => item.break).break;
checks(typography, [
  ['P086', 'preserve source paragraph boundaries across reading flow', s => {
    assert.equal(paragraphs(s).length, 17);
    assert.deepEqual(paragraphs(s).slice(0, 3).map(p => p.text), [calibrationTitle, 'Head pressure 2.84 bar', 'South  crest   stable']);
  }],
  ['P087', 'keep independently formatted runs distinct in a paragraph', s => {
    const runs = paragraph(s, 'Head pressure').runs;
    assert.deepEqual(runs.map(run => run.text), ['Head ', 'pressure ', '2.84 bar']);
    assert.deepEqual(runs.map(({ directFormat: f }) => [f.bold ?? null, f.italic ?? null, f.underlineStyle ?? null]), [
      [true, null, null], [null, true, null], [null, null, 'double'],
    ]);
  }],
  ['P088', 'retain repeated and boundary spaces marked xml:space preserve', s => {
    assert.equal(paragraph(s, 'South').text, 'South  crest   stable');
    assert.deepEqual(paragraph(s, 'Head pressure').runs.map(run => run.text), ['Head ', 'pressure ', '2.84 bar']);
    assert.match(part(s, 'word/document.xml'), /<w:t xml:space="preserve">South  crest   stable<\/w:t>/u);
  }],
  ['P089', 'distinguish line break, column break and hard page break tokens', s => {
    assert.deepEqual(breaks(s, 'FIELD '), { kind: 'line', source: 'br', clear: 'all' });
    assert.equal(breaks(s, 'First column').kind, 'column');
    assert.equal(breaks(s, 'Close of log').kind, 'page');
  }],
  ['P090', 'project a native tab as a tab stop character', s => {
    assert.match(paragraph(s, 'FIELD ').text, /\tValve/u);
    assert.match(part(s, 'word/document.xml'), /<w:tab\/>/u);
  }],
  ['P091', 'preserve optional and nonbreaking hyphen elements as different characters', s => {
    const runs = paragraph(s, 'FIELD ').runs.filter(run => run.hyphen);
    assert.deepEqual(runs.map(({ text, hyphen }) => [text.codePointAt(0), hyphen.kind]), [[0x2011, 'non-breaking'], [0xad, 'optional']]);
    assert.match(part(s, 'word/document.xml'), /<w:noBreakHyphen\/>[^\n]*<w:softHyphen\/>/u);
  }],
  ['P092', 'retain the native symbol code and the declared font', s => {
    assert.deepEqual(run(s, 'FIELD ', 1).symbol, { codePoint: 0xf057, character: String.fromCodePoint(0xf057), fontFamily: 'Symbol' });
    assert.match(part(s, 'word/document.xml'), /<w:sym w:font="Symbol" w:char="F057"\/>/u);
  }],
  ['P093', 'read East Asian combined text and preserve its bracket mode and group identity', s => {
    assert.deepEqual(run(s, 'East bank', 2).eastAsianLayout, { id: 4, combine: true, combineBrackets: 'round' });
    assert.equal(run(s, 'East bank', 1).text, '測点14');
  }],
  ['P094', 'retain distinct superscript and subscript runs', s => {
    assert.equal(run(s, 'H2O', 1).verticalAlign, 'subscript');
    assert.equal(run(s, 'H2O', 3).verticalAlign, 'superscript');
  }],
  ['P095', 'normalize size in half-points and tracking in twentieths of a point', s => {
    const shot = run(s, 'South');
    assert.equal(shot.fontSize, 14.5);
    assert.equal(shot.characterSpacing, 1.25);
  }],
  ['P096', 'retain explicit fonts for ASCII high ANSI East Asian and complex text', s => {
    const item = run(s, 'South');
    assert.deepEqual(item.fontReferences, { ascii: 'Menlo', hAnsi: 'Georgia', eastAsia: 'Hiragino Sans', cs: 'Geeza Pro' });
    assert.deepEqual([item.asciiFont, item.highAnsiFont, item.eastAsiaFont, item.complexScriptFont], ['Menlo', 'Georgia', 'Hiragino Sans', 'Geeza Pro']);
  }],
  ['P097', 'retain theme font references and resolve them to the authored theme', s => {
    const item = run(s, 'Field Desk');
    assert.deepEqual(item.fontReferences, { asciiTheme: 'majorHAnsi', hAnsiTheme: 'majorHAnsi', eastAsiaTheme: 'minorEastAsia', cstheme: 'minorBidi' });
    assert.deepEqual([item.fontFamily, item.eastAsiaFont, item.complexScriptFont], ['Georgia', 'Hiragino Sans', 'Geeza Pro']);
  }],
  ['P099', 'read the implicit true value for bold on the first run', s => {
    assert.equal(run(s, 'Head pressure').directFormat.bold, true);
    assert.equal(run(s, 'Head pressure', 1).directFormat.bold, undefined);
  }],
  ['P100', 'read the italic property on only the selected source run', s => {
    assert.equal(run(s, 'Head pressure', 1).directFormat.italic, true);
    assert.equal(run(s, 'Head pressure', 2).directFormat.italic, undefined);
  }],
  ['P101', 'differentiate single and double strikethrough', s => {
    assert.deepEqual(paragraph(s, 'Earlier reading').runs.slice(0, 2).map(r => [r.strike, r.doubleStrike ?? false]), [[true, false], [true, true]]);
  }],
  ['P102', 'preserve the original double underline style and ink', s => {
    const item = run(s, 'Head pressure', 2);
    assert.deepEqual([item.underline, item.underlineStyle, item.underlineColor], [true, 'double', '#145361']);
  }],
  ['P103', 'read background shading independently of highlight', s => {
    assert.deepEqual(run(s, 'Earlier reading', 2).shading, { pattern: 'clear', fill: '#D7E3E6' });
    assert.deepEqual(run(s, 'Earlier reading', 3).shading, { pattern: 'clear', fill: '#C9DCE2' });
  }],
  ['P104', 'recognize both highlighted and explicitly cleared states', s => {
    assert.deepEqual(paragraph(s, 'Earlier reading').runs.slice(2).map(run => [run.highlightName, run.highlight]), [['yellow', '#FFFF00'], ['none', null]]);
  }],
  ['P105', 'read the run border stroke width spacing and color', s => {
    assert.deepEqual(run(s, 'Gate certificate').border, { style: 'single', width: 1.5, space: 2, color: '#145361' });
  }],
  ['P106', 'project positive vertical offset from half-points', s => {
    assert.equal(run(s, 'Gate certificate', 1).position, 3.5);
  }],
  ['P107', 'read distinct proofing locales for each script role', s => {
    const item = run(s, 'Gate certificate', 1).directFormat;
    assert.deepEqual([item.language, item.eastAsiaLanguage, item.bidiLanguage], ['en-GB', 'ja-JP', 'ar-SA']);
  }],
  ['P108', 'retain the classic outlined glyph effect', s => {
    assert.equal(run(s, 'Inspection crest').outline, true);
    assert.match(part(s, 'word/document.xml'), /<w:outline\/>/u);
  }],
  ['P109', 'keep independent shadow emboss and imprint effects on neighboring runs', s => {
    const effects = paragraph(s, 'Inspection crest').runs.slice(1);
    assert.deepEqual(effects.map(({ shadow, emboss, imprint }) => [shadow ?? null, emboss ?? null, imprint ?? null]),
      [[true, null, null], [null, true, null], [null, null, true]]);
  }],
  ['P110', 'read Ruby base text pinyin and annotation parameters', s => {
    const item = run(s, 'Read marker', 1);
    assert.equal(item.text, '水位');
    assert.deepEqual([item.ruby.language, item.ruby.fontSize, item.ruby.raise, item.ruby.baseFontSize], ['zh-CN', 7, 10, 11]);
    assert.equal(item.ruby.annotationRuns.map(r => r.text).join(''), 'shuǐ wèi');
  }],
  ['P111', 'retain RTL paragraph and differently directed child runs', s => {
    assert.equal(format(s, 'معايرة').bidi, true);
    assert.deepEqual(paragraph(s, 'معايرة').runs.map(run => run.rightToLeft), [true, false]);
  }],
  ['P114', 'retain center and paragraph start alignment', s => {
    assert.equal(format(s, 'First-line offset').alignment, 'center');
    assert.equal(format(s, 'معايرة').alignment, 'start');
  }],
  ['P115', 'read physical and logical side indents and hanging and first-line distances', s => {
    const a = format(s, 'First-line offset'), b = format(s, 'Suspended reference');
    assert.deepEqual([a.startIndent, a.endIndent, a.firstLineIndent], [20, 10, 14]);
    assert.deepEqual([b.leftIndent, b.rightIndent, b.hangingIndent], [20, 8, 7]);
  }],
  ['P118', 'retain independent spacing before and after a paragraph', s => {
    const p = format(s, 'First-line offset');
    assert.deepEqual([p.spaceBefore, p.spaceAfter], [7.25, 12.25]);
  }],
  ['P119', 'read automatic fixed and minimum line heights using their own units', s => {
    assert.deepEqual(['First-line offset', 'Suspended reference', 'Final entry'].map(prefix => {
      const p = format(s, prefix);
      return [p.lineRule, p.lineSpacing];
    }), [['auto', 1.25], ['exact', 16.5], ['atLeast', 21.5]]);
  }],
  ['P123', 'read the page-break-before property independently of inline breaks', s => {
    assert.equal(format(s, 'Final entry').pageBreakBefore, true);
    assert.ok(paragraph(s, 'Final entry').runs.every(run => !run.break));
  }],
  ['P126', 'read the paragraph hyphenation override under active document defaults', s => {
    assert.equal(word(s).settings.flags.autoHyphenation, true);
    assert.equal(format(s, 'Final entry').suppressAutoHyphens, true);
  }],
  ['P176', 'project the document default proofing locales separately from run overrides', s => {
    assert.deepEqual(word(s).defaultLanguage, { language: 'en-GB', eastAsia: 'ja-JP', bidi: 'ar-SA' });
    assert.equal(run(s, 'Head pressure').directFormat.language, undefined);
    assert.equal(run(s, 'Head pressure').language, 'en-GB');
  }],
  ['P205', 'read the document variable table and retain it across edits', s => {
    assert.deepEqual(word(s).settings.documentVariables, [{ name: 'CalibrationCode', value: 'INT-04' }]);
    assert.match(part(s, 'word/settings.xml'), /w:name="CalibrationCode" w:val="INT-04"/u);
  }],
  ['P238', 'distinguish implicit on, explicit off, and an omitted boolean property', s => {
    assert.deepEqual(paragraph(s, 'معايرة').runs.map(run => run.directFormat.rightToLeft), [true, false]);
    assert.equal(run(s, 'South').directFormat.rightToLeft, undefined);
  }],
  ['P253', 'load the distinct major and minor theme font collections', s => {
    assert.deepEqual(word(s).themeFonts.major, { latin: 'Georgia', eastAsia: 'Hiragino Sans', complexScript: 'Geeza Pro', scripts: {} });
    assert.equal(word(s).themeFonts.minor.latin, 'Arial');
  }],
]);

const permit = () => roundTrip(39, 'West Reach', (session) => ({
  kind: 'word.updateContentControl', contentControlId: control(session, '3904').contentControlId, value: 'hold',
}));
const infra = () => roundTrip('sample1-infrastructure-e2e', 'Demonstration of DOCX support');
const bound = () => roundTrip('sample1-content-controls-e2e', 'Demonstration of DOCX support', session => ({
  kind: 'word.updateContentControl', contentControlId: control(session, '8100').contentControlId, value: 'Lin',
}));
const control = (session, id) => {
  const result = word(session).contentControls.find(item => item.id === id);
  assert.ok(result, 'Missing control ' + id);
  return result;
};
const field = (session, prefix) => word(session).fields.find(item => item.instruction.startsWith(prefix));
const imported = session => word(session).blocks.find(block => block.type === 'alt-chunk');

checks(permit, [
  ['P073', 'preserve the authored template relationship and original address', s => {
    assert.deepEqual([word(s).settings.template.id, word(s).settings.template.targetMode, word(s).settings.template.target],
      ['rTemplate', 'External', 'https://example.org/west-reach/templates/release.dotx']);
    assert.match(part(s, 'word/settings.xml'), /<w:attachedTemplate r:id="rTemplate"\/>/u);
  }],
  ['P077', 'preserve the independent Web settings part byte-for-byte', s => {
    const scope = word(s).webSettings;
    assert.equal(scope.partPath, 'word/webSettings.xml');
    assert.deepEqual(scope.flags, { optimizeForBrowser: true, allowPng: true });
    assert.deepEqual(scope.values, { pixelsPerInch: 96, targetScreenSize: '1024x768' });
    assert.equal(part(s, scope.partPath), part(permit().original, scope.partPath));
  }],
  ['P078', 'preserve the original external XSL resource and source relationship', s => {
    const transform = word(s).settings.saveTransform;
    assert.deepEqual([transform.id, transform.target, transform.targetMode, transform.solutionId],
      ['rTransform', 'https://example.org/west-reach/transforms/summary.xsl', 'External', 'WestReachNotice']);
    assert.match(part(s, 'word/_rels/settings.xml.rels'), /Type="[^"]+\/transform"[^>]*TargetMode="External"/u);
  }],
  ['P180', 'keep the Web view setting and zoom under the document settings part', s => {
    assert.equal(word(s).settings.partPath, 'word/settings.xml');
    assert.deepEqual(word(s).settings.view, { mode: 'web', zoomPercent: 100 });
    assert.equal(word(s).webSettings.values.targetScreenSize, '1024x768');
  }],
  ['P182', 'read the legacy forms-design switch from its original settings part', s => {
    assert.equal(word(s).settings.flags.formsDesign, true);
    assert.match(part(s, 'word/settings.xml'), /<w:formsDesign w:val="true"\/>/u);
  }],
  ['P200', 'retain each complex field boundary in source order with XML locations', s => {
    const outer = field(s, 'IF ');
    assert.deepEqual(outer.boundaries.map(({ kind, ordinal }) => [kind, ordinal]), [['begin', 0], ['separate', 4], ['end', 5]]);
    const xml = part(s, 'word/document.xml');
    for (const { kind, sourceSpan: { start, end } } of outer.boundaries) {
      assert.match(xml.slice(start, end), new RegExp('^<w:fldChar w:fldCharType="' + kind + '"'));
    }
  }],
  ['P204', 'record the child field and keep its instruction cache out of the document text', s => {
    const outer = field(s, 'IF '), inner = field(s, 'PAGE');
    assert.deepEqual(outer.nestedFieldIds, [inner.id]);
    assert.equal(inner.result, '1');
    assert.equal(outer.result, 'Release recorded');
    assert.equal(paragraph(s, 'Clearance').text, 'Clearance: Release recorded');
  }],
  ['P211', 'recognize the implicit rich text control with independent native runs', s => {
    const rich = control(s, '3906');
    assert.equal(rich.type, 'rich-text');
    assert.equal(rich.valueAst.name, 'sdtContent');
    assert.deepEqual(paragraph(s, 'Instructions').runs.slice(1).map(run => [run.text, run.bold ?? null, run.italic ?? null]), [
      ['Keep lock closed', true, null], [' until the relief line reaches 2 bar.', null, true],
    ]);
  }],
  ['P212', 'parse an authored date control value, date mask, locale, calendar and store mode', s => {
    const date = control(s, '3903');
    assert.equal(date.type, 'date');
    assert.equal(date.text, '22 Jan 2025');
    assert.deepEqual(date.date, { fullDate: '2025-01-22T09:30:00Z', format: 'dd MMM yyyy', language: 'en-GB', mappingType: 'dateTime', calendar: 'gregorian' });
  }],
  ['P214', 'save a combo box selection and retain its option list after reopening', s => {
    const decision = control(s, '3904');
    const updated = s === permit().reopened;
    assert.equal(decision.type, 'combo-box');
    assert.deepEqual(decision.listItems, [{ displayText: 'Approved', value: 'approved' }, { displayText: 'Hold', value: 'hold' }]);
    assert.deepEqual([decision.selectedValue, decision.text], updated ? ['hold', 'Hold'] : ['approved', 'Approved']);
    assert.match(part(s, 'word/document.xml'), new RegExp('w:lastValue="' + (updated ? 'hold' : 'approved') + '"'));
  }],
  ['P215', 'parse checked state independently from the checkbox text glyph', s => {
    assert.deepEqual([control(s, '3905').type, control(s, '3905').checked, control(s, '3905').text], ['checkbox', true, '☒']);
    assert.match(part(s, 'word/document.xml'), /<w14:checked w14:val="1"\/>/u);
  }],
  ['P216', 'read a picture control with a native DrawingML image and relationship', s => {
    assert.equal(control(s, '3901').valueAst.children[0].name, 'r');
    const item = paragraph(s, 'Release seal').runs.find(run => run.image);
    assert.equal(item.contentControl.type, 'picture');
    assert.equal(item.image.resourceId, 'word/media/calibration-seal.png');
    assert.match(part(s, 'word/_rels/document.xml.rels'), /rSeal[^>]*calibration-seal\.png/u);
  }],
  ['P217', 'retain building-block gallery category and uniqueness with rendered content', s => {
    assert.equal(control(s, '3909').type, 'building-block');
    assert.deepEqual(control(s, '3909').buildingBlock, { gallery: 'quickParts', category: 'River Operations', unique: true });
    assert.equal(paragraph(s, 'Signed release copy').text, 'Signed release copy retained for seven days.');
  }],
  ['P219', 'preserve group ownership and its descendant control identity', s => {
    const group = control(s, '3907');
    assert.equal(group.type, 'group');
    assert.equal(group.valueAst.children[0].name, 'p');
    assert.equal(control(s, '3908').parentContentControlId, group.contentControlId);
  }],
  ['P220', 'retain legacy form default value independently of its saved current text', s => {
    const legacy = field(s, 'FORMTEXT');
    assert.deepEqual(legacy.legacyForm, { type: 'text', name: 'PermitOffice', enabled: true, inputType: 'regular', defaultValue: 'West despatch' });
    assert.equal(legacy.result, 'East dispatch');
  }],
  ['P221', 'distinguish content and control locks and reject a locked native edit', s => {
    assert.equal(control(s, '3906').lock, 'control');
    assert.equal(control(s, '3908').lock, 'both');
    assert.throws(() => s.apply({ kind: 'word.updateContentControl', contentControlId: control(s, '3908').contentControlId, value: 'blocked' }), /locked/u);
    assert.equal(control(s, '3908').text, 'M. Adebayo');
  }],
  ['P240', 'keep the alternative source MIME, target relationship, and exact HTML bytes', s => {
    const item = imported(s);
    assert.deepEqual([item.partPath, item.contentType, item.sourceKind], ['word/afchunk/release-note.html', 'text/html', 'html']);
    assert.equal(part(s, item.partPath), part(permit().original, item.partPath));
  }],
  ['P241', 'project alternative content as typed paragraphs, formatted runs and a table', s => {
    const item = imported(s);
    assert.deepEqual(item.blocks.map(block => block.type), ['paragraph', 'paragraph', 'table']);
    assert.deepEqual(item.blocks[1].runs.map(run => [run.text, run.bold ?? null, run.italic ?? null]), [
      ['Check by 06:30', true, null], [' and ', null, null], ['archive the seal', null, true], ['.', null, null],
    ]);
    assert.deepEqual(item.blocks[2].rows[0].cells.map(cell => cell.blocks[0].text), ['Desk', 'West 2']);
    assert.equal(item.sourceAst.name, '#document');
  }],
  ['P252', 'read the document theme color remapping independently of named slots', s => {
    assert.deepEqual(word(s).settings.colorSchemeMapping, { bg1: 'light1', t1: 'dark1', accent1: 'accent3' });
  }],
  ['R060', 'display the original cached value when its source variable is unavailable', s => {
    assert.ok(!word(s).settings.documentVariables.some(variable => variable.name === 'MissingInspectCode'));
    assert.equal(field(s, 'DOCVARIABLE MissingInspectCode').result, 'WR-12 / retained reading');
    assert.equal(paragraph(s, 'Effective station code').text, 'Effective station code: WR-12 / retained reading');
  }],
]);

checks(infra, [
  ['P079', 'associate glossary entries with the related glossary document part', s => {
    const entry = word(s).glossary[0];
    assert.equal(entry.partPath, 'word/glossary/document.xml');
    assert.equal(relations(s, 'word/document.xml').relationships.find(item => item.type.endsWith('/glossaryDocument')).resolvedTarget, entry.partPath);
  }],
  ['P081', 'separate the mail merge header source from its full data relationship', s => {
    const mail = word(s).settings.mailMerge;
    assert.deepEqual([mail.headerSourcePartPath, mail.dataSourcePartPath], ['word/mailMerge/header.txt', 'word/mailMerge/contacts.xml']);
    assert.notDeepEqual(s.readPart(mail.headerSourcePartPath), s.readPart(mail.dataSourcePartPath));
  }],
  ['P207', 'read name category and style of the related document building block', s => {
    const entry = word(s).glossary[0];
    assert.deepEqual([entry.name, entry.category, entry.gallery, entry.styleId], ['Echo Ink reusable clause', 'Echo Ink', 'autoText', 'Normal']);
  }],
  ['P224', 'parse dynamic mail merge field mapping and physical column index', s => {
    assert.deepEqual(word(s).settings.mailMerge.odso.fieldMappings, [{ type: 'dbColumn', name: 'FirstName', mappedName: 'First_Name', column: 0, dynamicAddress: true }]);
  }],
]);
checks(bound, [
  ['P208', 'resolve a namespace-qualified XPath and save the associated XML data through the native command', s => {
    const value = s === bound().reopened ? 'Lin' : 'Ada';
    const item = control(s, '8100');
    assert.equal(item.dataBinding.xpath, '/c:customer/c:name[1]');
    assert.equal(item.dataBinding.matchedNodeCount, 1);
    assert.equal(item.dataBinding.value, value);
    assert.equal(item.text, value);
    assert.match(part(s, item.dataBinding.customXmlPartPath), new RegExp('<c:name>' + value + '</c:name>'));
  }],
  ['P209', 'retain the original XPath prefix mapping in the native source after a bound change', s => {
    assert.equal(control(s, '8100').dataBinding.prefixMappings, "xmlns:c='urn:echoink:customer'");
    assert.match(part(s, 'word/document.xml'), /w:prefixMappings="xmlns:c='urn:echoink:customer'"/u);
  }],
  ['P210', 'keep multiline plain text type and attached data value', s => {
    const item = control(s, '8100');
    assert.equal(item.type, 'plain-text');
    assert.equal(item.multiline, true);
    assert.equal(item.text, item.dataBinding.value);
  }],
  ['P218', 'retain the repeating region with item links and per-record values', s => {
    const group = control(s, '8200');
    // The original uses w15:val rather than WML attributes. The lock
    // element with no WML value is on, and the unknown properties survive.
    assert.deepEqual(group.repeatingSection, { allowInsertDelete: false, itemCount: 2 });
    assert.match(part(s, 'word/document.xml'), /<w15:sectionTitle w15:val="订单"/u);
    assert.match(part(s, 'word/document.xml'), /<w15:doNotAllowInsertDeleteSection w15:val="0"/u);
    assert.deepEqual(['8211', '8212'].map(id => {
      const item = control(s, id);
      return [item.repeatingSectionParentId, item.repeatingSectionItemIndex, item.dataBinding.value];
    }), [[group.contentControlId, 0, 'Book'], [group.contentControlId, 1, 'Pen']]);
  }],
]);

for (const [id, controlType, title, value, choices] of [
  ['E222', 'text', 'Dispatch memo', 'Check relief line'],
  ['E224', 'date', 'Restock date', '2026-03-12'],
  ['E225', 'dropdown', 'Inspection outcome', 'Hold', ['Hold', 'Proceed']],
]) test('DOCX-' + id + ' insert ' + controlType + ' through a native AST command and reopen the saved file', () => {
  const { input } = permit();
  const session = open('west-reach.docx', input);
  const afterParagraphId = paragraph(session, 'Maintenance packet').id;
  session.apply({ kind: 'word.insertContentControl', controlType, title, value, choices, afterParagraphId });
  const verify = s => {
    const item = word(s).contentControls.find(control => control.title === title);
    assert.ok(item);
    assert.equal(item.type, controlType === 'text' ? 'plain-text' : controlType);
    assert.equal(item.text, value);
    const shown = paragraphs(s).findIndex(block => block.text === value);
    assert.equal(paragraphs(s)[shown - 1].id, afterParagraphId);
    if (choices) assert.deepEqual(item.listItems.map(item => item.value), choices);
    if (controlType === 'date') assert.equal(item.date.fullDate, '2026-03-12T00:00:00Z');
  };
  verify(session);
  assert.ok(session.undo());
  assert.ok(session.redo());
  verify(open('west-reach-saved.docx', session.serialize()));
});
