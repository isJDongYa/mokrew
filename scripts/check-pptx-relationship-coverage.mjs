import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const ledger = resolve(process.argv[3] ?? '../design/pptx-relationship-coverage.tsv');
const detailedLedger = process.argv[4] ? resolve(process.argv[4]) : undefined;
const output = process.argv[5] ? resolve(process.argv[5]) : undefined;
const load = (name, path) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', name, 'dist', path)));
const { createPptxDocumentSession } = await load('growth.document.pptx', 'engine/pptxRuntime/session.js');
const { inspectOoxmlRelationshipGraph, updateOoxmlRelationships } = await load('document', 'opc/ooxml/relationships.js');
const { readOoxmlArchive, writeArchiveText, writeOoxmlArchive } = await load('document', 'opc/opc/package.js');
const { decodeOoxmlXmlSource, parseOoxmlXml } = await load('document', 'opc/ooxml/xmlAst.js');

function readLedger(path) {
  const [header, ...lines] = readFileSync(path, 'utf8').trimEnd().split('\n');
  const fields = header.split('\t');
  return lines.map(line => {
    const values = line.split('\t');
    return Object.fromEntries(fields.map((field, index) => [field, values[index] ?? '']));
  });
}

const rows = readLedger(ledger);
const nativeProof = new Set(['explicit', 'implicit', 'package', 'package-or-part', 'diagram-data-reference', 'example']);
const isKnownProfile = profile => ['Strict', 'Transitional'].includes(profile);
const sha256 = data => createHash('sha256').update(data).digest('hex');
const key = (uri, mode) => JSON.stringify([uri, mode]);
const expandedName = ({ namespaceUri, localName }) => namespaceUri ? '{' + namespaceUri + '}' + localName : localName;
const findRelationship = (session, row) => {
  const query = row.type;
  const { total, pageSize, rows: first } = session.inspectPackage({ section: 'relationships', query });
  const match = candidate => candidate.key === row.id && candidate.detail.part === row.relationships
    && candidate.detail.type === row.type;
  const seen = first.find(match);
  if (seen) return seen;
  for (let offset = pageSize; offset < total; offset += pageSize) {
    const record = session.inspectPackage({ section: 'relationships', query, offset }).rows.find(match);
    if (record) return record;
  }
};

test('PPTX relationship catalog has exact OPC graph probes for each registered URI and allowed mode', () => {
  assert.equal(new Set(rows.map(row => row.type)).size, rows.length);
  assert.ok(rows.length >= 97);
  const material = 'reference/payload/witness.xml';
  const source = 'reference/format/owner.xml';
  const types = '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    + '<Default Extension="xml" ContentType="application/xml"/></Types>';
  for (const row of rows) {
    const modes = row.intendedMode === 'Observed' ? [row.actualMode] : row.intendedMode.split('/');
    for (const targetMode of modes) {
      const external = targetMode === 'External';
      const target = external ? 'https://reference.example.invalid/presentations/page?node=2#slide4' : '../payload/witness.xml';
      const probe = new Map();
      writeArchiveText(probe, '[Content_Types].xml', types);
      writeArchiveText(probe, source, '<owner/>');
      writeArchiveText(probe, material, '<witness/>');
      const relation = { id: 'rReference', type: row.type, targetMode, target };
      const receipt = updateOoxmlRelationships(probe, source, { upsert: [relation] });
      assert.ok(receipt.changed, row.type);
      const graph = inspectOoxmlRelationshipGraph(probe);
      assert.deepEqual(graph.issues, [], row.type);
      const actual = graph.relationshipSets.find(set => set.sourcePart === source).relationships[0];
      assert.deepEqual([actual.id, actual.type, actual.targetMode, actual.target, actual.resolvedTarget],
        [relation.id, row.type, targetMode, target, external ? target : material], row.type);
      assert.equal(updateOoxmlRelationships(probe, source, { upsert: [relation] }).changed, false, row.type);
      if (!external) {
        probe.delete(material);
        assert.deepEqual(inspectOoxmlRelationshipGraph(probe).issues, [
          { kind: 'dangling', sourcePart: source, relationshipId: relation.id, target: material },
        ], row.type);
      }
      assert.deepEqual(updateOoxmlRelationships(probe, source, { removeIds: [relation.id] }).removed, [relation.id], row.type);
      assert.equal(inspectOoxmlRelationshipGraph(probe).issues.length, 0, row.type);
    }
  }
});

function hasReference(node, row) {
  if (node.kind === 'element' && expandedName(node.name) === row.referenceElement
      && node.attributes.some(attribute => expandedName(attribute.name) === row.referenceAttribute && attribute.value === row.id)) {
    return true;
  }
  return node.children?.some(child => hasReference(child, row)) === true;
}

function verifyRelationships(session, registrations) {
  for (const row of registrations) {
    const label = [row.fixture, row.relationships, row.type, row.id].join(' ');
    const inspection = findRelationship(session, row);
    assert.ok(inspection, label);
    const { detail } = inspection;
    assert.deepEqual([detail.type, detail.target, detail.mode], [row.type, row.target, row.actualMode], label);
    assert.equal(detail.diagnostic, undefined, label);
    if (isKnownProfile(row.profile)) assert.equal(session.ast().source.conformance, row.profile.toLowerCase(), label);
    const edges = session.ast().source.relationshipSets;
    const owner = edges.find(set => set.relationshipPart === row.relationships);
    assert.ok(owner, label);
    const edge = owner.relationships.find(found => found.id === row.id);
    assert.ok(edge, label);
    assert.equal(edge.type, row.type, label);
    assert.equal(edge.targetMode, row.actualMode, label);
    assert.equal(edge.target, row.target, label);
    assert.equal(edge.resolvedTarget, detail.resolvedTarget, label);

    if (row.owner) assert.equal(owner.sourcePart || '/', row.owner, label);
    if (row.owner) assert.equal(detail.source, row.owner, label);
    if (row.ownerRoot.startsWith('{')) {
      const parsed = parseOoxmlXml(decodeOoxmlXmlSource(session.readPart(row.owner)), row.owner);
      assert.equal(expandedName(parsed.children.find(node => node.kind === 'element').name), row.ownerRoot, label);
    }
    if (row.referencePart) {
      const parsed = parseOoxmlXml(decodeOoxmlXmlSource(session.readPart(row.referencePart)), row.referencePart);
      assert.ok(hasReference(parsed, row), label);
    }
    if (row.actualMode === 'External') {
      assert.equal(detail.resolvedTarget, row.target, label);
      continue;
    }
    // The package relationship can carry a query or fragment on a real child part.
    const targetPath = detail.resolvedTarget.split(/[?#]/u, 1)[0];
    if (row.resolvedTarget) assert.equal(targetPath, row.resolvedTarget, label);
    const bytes = session.readPart(targetPath);
    assert.ok(bytes?.byteLength > 0 || bytes && row.type.endsWith('/digital-signature/origin'), label);
    if (row.targetContentType) {
      const declared = session.inspectPackage({ section: 'parts', query: targetPath }).rows.find(found => found.key === targetPath);
      assert.equal(declared?.detail.contentType, row.targetContentType, label);
    }
    if (row.targetRoot) {
      const parsed = parseOoxmlXml(decodeOoxmlXmlSource(bytes), targetPath);
      assert.equal(expandedName(parsed.children.find(node => node.kind === 'element').name), row.targetRoot, label);
    }
  }
}

function pickBackground(slide) {
  return slide.background?.fill?.color === '#B9D4E3' ? '#CAD3BE' : '#B9D4E3';
}

const packageCase = /(?:^|\/)pptx-relationships-(?:strict|transitional)/u;
const smartTagsType = 'http://schemas.microsoft.com/office/2006/relationships/smartTags';
const smartTagsPart = 'ppt/smartTags/authoringStore.bin';
const smartTagsMime = 'application/vnd.ms-powerpoint.smartTags';
const legacyRows = () => rows.filter(row => row.fixture).map(row => ({
  ...row, ownerRoot: '', referencePart: '', targetRoot: '', roleCheck: 'physical',
}));
const allWitnesses = detailedLedger ? readLedger(detailedLedger) : legacyRows();
const tested = detailedLedger ? allWitnesses.filter(row => nativeProof.has(row.roleCheck)
  || row.roleCheck === 'compatibility-only') : allWitnesses;

// Two archival relationship witnesses also contain an intentional unrelated
// malformed URI. Keep the original failure visible, then require a clean
// validation on a derivative whose only change is that one target.
async function checkWitnessSchema(name,session,bytes) {
  const result=await session.validateSchema({});
  if (!['pptx-relationships-transitional-core-variant.pptx','pptx-relationships-transitional-metadata.pptx'].includes(basename(name))) {
    assert.equal(result.invalidParts,0,JSON.stringify(result.issues));
    return result;
  }
  const part='package/hall/_rels/inspection.xml.rels';
  assert.equal(result.invalidParts,1);
  assert.equal(result.issueCount,1);
  const [issue]=result.issues;
  assert.deepEqual([issue.part,issue.relationshipId,issue.target,issue.targetMode,issue.code,issue.origin,issue.xpath],
    [part,'invalidExampleUri','https://example.com/a%Q0','External','invalid-target-uri','inherited','/Relationships/Relationship[5]/@Target']);
  const check=readOoxmlArchive(bytes);
  const xml=decodeOoxmlXmlSource(check.get(part));
  assert.equal(xml.split(issue.target).length,2);
  writeArchiveText(check,part,xml.replace(issue.target,'https://example.com/a%20'));
  const corrected=createPptxDocumentSession('corrected.pptx',writeOoxmlArchive(check));
  try {
    const clean=await corrected.validateSchema({});
    assert.equal(clean.invalidParts,0,JSON.stringify(clean.issues));
    assert.equal(clean.checkedParts,result.checkedParts);
  } finally { corrected.close(); }
  return result;
}

test('PPTX verifies native source and target roles in test1 and reopens Compiler output', async () => {
  const registrations = Map.groupBy(tested, row => row.fixture);
  assert.ok(tested.length >= 50);
  const reports = [];
  for (const [name, references] of registrations) {
    const bytes = readFileSync(join(fixtures, name));
    const originalHash = sha256(bytes);
    if (detailedLedger) assert.ok(references.every(row => row.sha256 === originalHash), name);
    const sourceParts = readOoxmlArchive(bytes);
    const session = createPptxDocumentSession(name, bytes);
    try {
      verifyRelationships(session, references);
      const slide = session.ast().presentation.slides[0];
      assert.ok(session.preview().presentation.slides[0].elements.length, name);
      const signed = session.inspectPackage({ section: 'signatures' }).signatureState === 'present';
      const beforeSchema = packageCase.test(name) ? await checkWitnessSchema(name,session,bytes) : undefined;
      const color = pickBackground(slide);
      if (!signed) {
        const change = session.apply({ kind: 'presentation.setSlideBackground', slideId: slide.id, background: { color } });
        assert.equal(change.changed, true, name);
        assert.equal(session.ast().presentation.slides[0].background.fill.color, color, name);
        assert.equal(session.state().legacyFallbackCount, 0, name);
      }
      const saved = session.save();
      if (signed) assert.deepEqual(saved, bytes, name);
      const resultParts = readOoxmlArchive(saved);
      for (const { relationships, resolvedTarget, actualMode } of references) {
        assert.deepEqual(resultParts.get(relationships), sourceParts.get(relationships), relationships);
        if (actualMode === 'Internal' && resolvedTarget && resolvedTarget !== slide.partPath) {
          assert.deepEqual(resultParts.get(resolvedTarget), sourceParts.get(resolvedTarget), resolvedTarget);
        }
      }
      const reopened = createPptxDocumentSession(name, saved);
      try {
        verifyRelationships(reopened, references);
        if (!signed) assert.equal(reopened.preview().presentation.slides[0].background.fill.color, color, name);
        const afterSchema = beforeSchema ? await checkWitnessSchema(name,reopened,saved) : undefined;
        if (afterSchema) assert.deepEqual(afterSchema.issues,beforeSchema.issues);
        const outputName = output ? join(output, 'saved', basename(name)) : null;
        if (outputName) {
          mkdirSync(join(output, 'saved'), { recursive: true });
          writeFileSync(outputName, saved);
        }
        reports.push({name, originalHash, reopenedHash: sha256(saved), caseCount: references.length,
                      sourceValidParts: beforeSchema?.checkedParts, reopenedValidParts: afterSchema?.checkedParts,
                      ...(afterSchema?.issues.length ? {inheritedRelationshipIssues:afterSchema.issues} : {}),
                      editedAst: !signed, outputName});
      } finally { reopened.close(); }
    } finally { session.close(); }
  }
  if (!detailedLedger) return;
  const allNative = new Set(allWitnesses.map(row => key(row.type, row.expectedMode)));
  const required = new Set(rows.flatMap(row => row.intendedMode === 'Observed' ? [] : row.intendedMode.split('/')
    .map(mode => key(row.type, mode))));
  assert.ok([...required].every(value => allNative.has(value)), 'per-mode ledger missing a catalog row');
  const missing = allWitnesses.filter(row => !nativeProof.has(row.roleCheck));
  const status = { types: rows.length, cases: allWitnesses.length, passed: allWitnesses.length - missing.length, checked: tested.length, missing, reports,
    inventorySha256: sha256(readFileSync(ledger)), nativeLedgerSha256: sha256(readFileSync(detailedLedger)) };
  console.log('PPTX relationship role coverage', JSON.stringify({ ...status, reports: reports.length }));
  if (output) writeFileSync(join(output, 'native-relationship-result.json'), JSON.stringify(status, null, 2) + '\n');
  if (process.env.PPTX_REQUIRE_COMPLETE_RELATIONSHIPS === '1') assert.deepEqual(missing, []);
});

if (detailedLedger) test('PowerPoint SmartTags resolves the explicit binary store in both OOXML profiles after native AST save', async () => {
  const registered = allWitnesses.find(row => row.type === smartTagsType);
  assert.equal(registered.roleCheck, 'explicit');
  assert.equal(registered.expectedMode, 'Internal');
  const reports = [];
  for (const [profile, pml, office, id] of [
    ['Strict', 'http://purl.oclc.org/ooxml/presentationml/main', 'http://purl.oclc.org/ooxml/officeDocument', 'rStrictSmartTags'],
    ['Transitional', 'http://schemas.openxmlformats.org/presentationml/2006/main',
      'http://schemas.openxmlformats.org/officeDocument/2006', 'rTransitionalSmartTags'],
  ]) {
    const name = `regressions/relationship-witnesses/pptx-relationships-${profile.toLowerCase()}-smart-tags.pptx`;
    const bytes = readFileSync(join(fixtures, name));
    const parts = readOoxmlArchive(bytes);
    const relationship = { ...registered, profile, fixture: name, id, ownerRoot: `{${pml}}presentation`,
      referenceElement: `{${pml}}smartTags`, referenceAttribute: `{${office}/relationships}id` };
    const observe = async session => {
      verifyRelationships(session, [relationship]);
      const records = session.inspectPackage({ section: 'source-attributes', part: 'ppt/presentation.xml',
        query: `name=${relationship.referenceAttribute} parent=${relationship.referenceElement}` });
      assert.equal(records.total, 1);
      const value = records.rows[0].detail;
      assert.equal(value.value, id);
      assert.equal(value.path, `/${relationship.ownerRoot}[1]/${relationship.referenceElement}[1]`);
      const binary = session.readPart(smartTagsPart);
      assert.equal(binary.byteLength, 20);
      // Header-free SmartTagStore11Container with a version 1.0 PropertyBagStore.
      const view = new DataView(binary.buffer, binary.byteOffset, binary.byteLength);
      assert.deepEqual([view.getUint32(0, true), view.getUint32(4, true), view.getUint16(8, true),
        view.getUint16(10, true), view.getUint32(12, true), view.getUint32(16, true)], [0, 0, 12, 0x0100, 0, 0]);
      assert.ok(!session.ast().source.relationshipSets.some(set => set.sourcePart === smartTagsPart));
      const schema = await session.validateSchema({});
      assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
      return { ownerAttributes: value, binarySha256: sha256(binary), mime: smartTagsMime, schemaParts: schema.checkedParts };
    };
    const session = createPptxDocumentSession(name, bytes);
    try {
      const before = await observe(session);
      const slide = session.ast().presentation.slides[0];
      assert.equal(session.apply({ kind: 'presentation.setSlideBackground', slideId: slide.id,
        background: { color: '#B9D4E3' } }).changed, true);
      assert.equal(session.state().legacyFallbackCount, 0);
      const saved = session.save();
      const savedParts = readOoxmlArchive(saved);
      assert.deepEqual([...parts.keys()].filter(part => !Buffer.from(parts.get(part)).equals(Buffer.from(savedParts.get(part)))), [slide.partPath]);
      const reopened = createPptxDocumentSession(name, saved);
      try {
        assert.equal(reopened.preview().presentation.slides[0].background.fill.color, '#B9D4E3');
        const after = await observe(reopened);
        assert.deepEqual(after, before);
        const outputName = output ? join(output, 'saved', basename(name)) : null;
        if (outputName) writeFileSync(outputName, saved);
        reports.push({ name, profile, originalHash: sha256(bytes), reopenedHash: sha256(saved), relationship,
          before, after, outputName });
      } finally { reopened.close(); }
    } finally { session.close(); }
  }
  if (output) writeFileSync(join(output, 'smart-tags-native-result.json'), JSON.stringify(reports, null, 2) + '\n');
});

if (detailedLedger) test('PPTX Strict HTML publication URI has a compatibility witness and the native Strict element is schema-invalid', async () => {
  const strictType = 'http://purl.oclc.org/ooxml/officeDocument/relationships/htmlPubSaveAs';
  const ordinary = allWitnesses.find(row => row.profile === 'Transitional' && row.type.endsWith('/htmlPubSaveAs'));
  const mixed = allWitnesses.find(row => row.type === strictType);
  assert.equal(ordinary?.roleCheck, 'explicit');
  assert.equal(mixed?.roleCheck, 'compatibility-only');
  const name = mixed.fixture;
  const original = readFileSync(join(fixtures, name));
  const session = createPptxDocumentSession(name, original);
  try {
    verifyRelationships(session, [mixed]);
    assert.equal((await session.validateSchema({})).invalidParts, 0);
    const parts = readOoxmlArchive(original);
    const owner = mixed.owner;
    const xml = decodeOoxmlXmlSource(parts.get(owner));
    const choice = /<p:ext uri="urn:test1:strict-html-reference-compatibility"><legacy:htmlPubPr[^>]*\/><\/p:ext>/u;
    assert.match(xml, choice);
    writeArchiveText(parts, owner, xml.replace(choice, '').replace('<p:extLst>',
      '<p:htmlPubPr xmlns:r="http://purl.oclc.org/ooxml/officeDocument/relationships" r:id="rPublish"/>'
        + '<p:extLst>'));
    const assembled = writeOoxmlArchive(parts);
    const invalid = createPptxDocumentSession(name, assembled);
    try {
      const schema = await invalid.validateSchema({ part: owner });
      assert.equal(schema.family, 'strict');
      assert.equal(schema.checkedParts, 1);
      assert.equal(schema.invalidParts, 1);
      assert.ok(schema.issues.some(issue => /htmlPubPr/u.test(issue.detail) && /not expected/u.test(issue.detail)));
      if (output) {
        writeFileSync(join(output, 'strict-html-publication-source-conflict.json'), JSON.stringify({
          standard: 'ECMA-376-1 §13.4',
          hierarchy: 'p:presentationPr / p:htmlPubPr',
          compatibilitySha256: sha256(original),
          compatibilityReference: mixed,
          transitionalReference: ordinary,
          strictSchemaIssues: schema.issues,
        }, null, 2) + '\n');
      }
    } finally { invalid.close(); }
  } finally { session.close(); }
});
