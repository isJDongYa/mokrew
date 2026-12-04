import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';

const path = resolve(process.argv[2] ?? '../../test_echo_code/test1');
const fixtures = join(path, '__echoink_document_fixtures__', 'docx');
const output = resolve(process.argv[3] ?? 'dist/test-results/docx-auxiliary');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const importTree = relative => import(pathToFileURL(join(tree, 'node_modules', '@mokrew', relative)).href);
const { createDocxDocumentSession: open } = await importTree('growth.document.docx/dist/engine/docxRuntime/session.js');
const { prepareWordSchemaXml } = await importTree('growth.document.docx/dist/engine/docxRuntime/wordSchemaXml.js');
const { parseOoxmlXml } = await importTree('document/dist/opc/ooxml/xmlAst.js');
const { OOXML_NAMESPACE } = await importTree('document/dist/opc/ooxml/namespaces.js');

const register = 'docx-48-master-register.docx';
const chapter = 'docx-48-subdocument-chapter.docx';
const frames = 'docx-48-frameset-register.docx';
const attachments = 'docx-48-attachment-register.docx';
const scoped = 'docx-48-schema-scope.docx';
const invalid = 'docx-48-schema-invalid.docx';
const damaged = 'docx-48-damaged-import.docx';
const strict = 'docx-37-canal-service-notice-strict.docx';
const documentPart = 'word/document.xml';
const relsPart = 'word/_rels/document.xml.rels';
const transitionNotes = 'Closed gate verified by the A48 inspection desk.';
const word = session => session.preview().word.blocks;
const aux = session => session.preview().wordPackage.auxiliary;
const load = name => open(name, readFileSync(join(fixtures, name)));
function saveEdit(name) {
  const session = load(name);
  assert.equal(session.apply({ kind: 'word.insertParagraph', text: transitionNotes }).changed, true);
  assert.equal(session.state().legacyFallbackCount, 0);
  const saved = session.save();
  const outputFile = join(output, name);
  writeFileSync(outputFile, saved);
  const reopened = open(name, readFileSync(outputFile));
  assert.ok(word(reopened).some(block => block.text === transitionNotes));
  return reopened;
}
mkdirSync(output, { recursive: true });

test('DOCX-P074 parses an authored subdocument reference at its source anchor', () => {
  const session = load(register);
  const [linked, missing] = aux(session).subdocuments;
  assert.deepEqual([linked.id, linked.part, linked.relationshipPart, linked.target, linked.targetMode],
    ['rGateChapter', documentPart, relsPart, chapter, 'External']);
  const source = session.readPart(documentPart).toString();
  assert.match(source.slice(linked.sourceSpan.start, linked.sourceSpan.end), /<w:subDoc r:id="rGateChapter"\/>/u);
  assert.equal(missing.id, 'rUnlistedChapter');
  assert.ok(word(load(chapter)).some(block => block.text === 'Downstream Lift Gate Procedure'));
});

test('DOCX-P075 preserves the master and subordinate relationship across a native save', () => {
  const initial = load(register);
  const reopened = saveEdit(register);
  assert.deepEqual(reopened.readPart(relsPart), initial.readPart(relsPart));
  assert.equal(aux(reopened).subdocuments[0].target, chapter);
  assert.match(reopened.readPart(documentPart).toString(), /<w:subDoc r:id="rGateChapter"\/>/u);
});

test('DOCX-P076 parses legacy frames in authored hierarchy and preserves the two part files', () => {
  const initial = load(frames), reopened = saveEdit(frames);
  const frameSet = aux(reopened).frameset;
  assert.equal(frameSet.part, 'word/webSettings.xml');
  assert.deepEqual([frameSet.title, frameSet.layout, frameSet.children[1].layout], ['Lift gate handover', 'rows', 'cols']);
  const frame = frameSet.children[0], unavailable = frameSet.children[1].children[0];
  assert.deepEqual([frame.name, frame.size, frame.marginWidth, frame.scrollbar, frame.reference.target],
    ['Operation log', '216', '12', 'auto', chapter]);
  assert.equal(unavailable.reference.id, 'rFrameArchiveMissing');
  for (const part of ['word/webSettings.xml', 'word/_rels/webSettings.xml.rels']) {
    assert.deepEqual(reopened.readPart(part), initial.readPart(part));
  }
});

test('DOCX-P080 reads additional characteristic name, relation, value and vocabulary', () => {
  const original = load(register), reopened = saveEdit(register);
  const annotation = 'customXml/gate-characteristics.xml';
  assert.deepEqual(aux(reopened).characteristics, [
    { part: annotation, key:'InspectionPrecision', value:'0.1', relation:'ge', vocabulary:'urn:canal:inspection' },
    { part: annotation, key:'RegistryRevision', value:'A48', relation:'eq', vocabulary:undefined },
  ]);
  assert.deepEqual(reopened.readPart(annotation), original.readPart(annotation));
});

test('DOCX-P082 distinguishes a declared embedded MIME type and an inferred linked MIME type', () => {
  const initial = load(attachments), reopened = saveEdit(attachments);
  const [embedded, linked, opaque] = aux(reopened).attachments;
  const mime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  assert.deepEqual([embedded.id, embedded.contentType, embedded.contentTypeSource], ['rEmbedSheet', mime, 'package']);
  assert.deepEqual([linked.id, linked.target, linked.contentType, linked.contentTypeSource],
    ['rRemoteSheet', 'https://example.org/river/reading.xlsx', mime, 'path']);
  assert.deepEqual([opaque.id, opaque.contentType, opaque.contentTypeSource],
    ['rOpaqueCapsule', 'application/vnd.openxmlformats-officedocument.oleObject', 'package']);
  assert.deepEqual(reopened.readPart(embedded.targetPart), initial.readPart(embedded.targetPart));
});

test('DOCX-V017 reports the source element and missing external relationship-part location', () => {
  const reopened = saveEdit(register);
  const [diagnostic] = aux(reopened).diagnostics;
  const { id, reason, part, sourceSpan, relationshipPart } = diagnostic;
  assert.deepEqual([id, reason, part, relationshipPart], ['rUnlistedChapter', 'missing-relationship', documentPart, relsPart]);
  const xml = reopened.readPart(part).toString();
  assert.match(xml.slice(sourceSpan.start, sourceSpan.end), /rUnlistedChapter/u);
  assert.doesNotMatch(reopened.readPart(relationshipPart).toString(), /rUnlistedChapter/u);
});

test('DOCX-V020 preserves the opaque OLE payload and the authored raster preview', () => {
  const initial = load(attachments), reopened = saveEdit(attachments);
  const drawing = word(reopened).find(block => block.drawingKind === 'embedded-object');
  assert.equal(drawing.programId, 'Word.Document.8');
  const part = drawing.objectResourceId;
  const preview = drawing.previewResourceId;
  assert.deepEqual([part, preview], ['word/embeddings/archive-report.bin', 'word/media/image1.png']);
  assert.deepEqual(reopened.readPart(part), initial.readPart(part));
  assert.deepEqual(reopened.readPart(part), readFileSync(join(path, 'files', 'sample5.doc')));
  assert.deepEqual(reopened.readPart(preview), initial.readPart(preview));
  assert.equal(reopened.readPreviewResource(preview).mimeType, 'image/png');
});

test('DOCX-V019 keeps a malformed import as a recoverable source part', () => {
  const source = load(damaged), reopened = saveEdit(damaged);
  const part = 'word/import/a48-damaged-receipt.xml';
  const chunk = word(reopened).find(block => block.type === 'alt-chunk');
  assert.equal(chunk.partPath, part);
  assert.equal(chunk.contentType, 'application/xml');
  assert.equal(chunk.recovery.state, 'source-retained');
  assert.equal(chunk.materializable, false);
  assert.match(chunk.recovery.detail, /unclosed tag/u);
  assert.deepEqual(reopened.readPart(part), source.readPart(part));
  assert.deepEqual(reopened.readPart(relsPart), source.readPart(relsPart));
  assert.deepEqual(reopened.readPart('word/numbering.xml'), source.readPart('word/numbering.xml'));
  assert.ok(word(reopened).some(block => block.text === 'Operations continued in the rest of the document.'));
});

test('DOCX-P063 validates the preprocessed XSD view and preserves the authored MCE source', async () => {
  const session = load(scoped);
  const xml = session.readPart(documentPart).toString();
  const ast = parseOoxmlXml(xml, documentPart);
  const supported = new Set([OOXML_NAMESPACE.wordprocessingml, OOXML_NAMESPACE.xml, OOXML_NAMESPACE.xmlns]);
  const prepared = prepareWordSchemaXml(ast, supported);
  assert.doesNotMatch(prepared, /<mc:AlternateContent|old:serial=|<old:entry|<future:class/u);
  assert.match(prepared, /<text:r[^>]*xmlns:text="http:\/\/schemas\.openxmlformats\.org\/wordprocessingml\/2006\/main"[^>]*>/u);
  assert.match(prepared, /Current document branch retained/u);
  assert.match(xml, /<mc:AlternateContent|old:serial=/u);
  const doctype = parseOoxmlXml('<!DOCTYPE document><document/>', documentPart);
  assert.throws(() => prepareWordSchemaXml(doctype, supported), /does not allow a document type declaration/u);
  assert.equal((await session.validateSchema()).invalidParts, 0);
  const reopened = saveEdit(scoped);
  assert.match(reopened.readPart(documentPart).toString(), /A48-retain-on-save/u);
  assert.equal((await reopened.validateSchema()).invalidParts, 0);
  const rejection = await load(invalid).validateSchema();
  assert.equal(rejection.invalidParts, 1);
  assert.ok(rejection.issues.some(issue => issue.part === documentPart && issue.detail.includes('authored-invalid-alignment-a48')));
});

test('DOCX-V007 validates the Strict source and the native Strict save', async () => {
  for (const session of [load(strict), saveEdit(strict)]) {
    const schema = await session.validateSchema();
    assert.equal(schema.family, 'strict');
    assert.ok(schema.checkedParts >= 1);
    assert.deepEqual(schema.issues, []);
  }
});

test('DOCX-V008 validates a real Transitional package with VML and OLE syntax', async () => {
  for (const session of [load(attachments), saveEdit(attachments)]) {
    const report = await session.validateSchema();
    assert.equal(report.family, 'transitional');
    assert.ok(report.checkedParts > 2);
    assert.deepEqual(report.issues, []);
    assert.match(session.readPart(documentPart).toString(), /<v:shape|<o:OLEObject/u);
  }
});
