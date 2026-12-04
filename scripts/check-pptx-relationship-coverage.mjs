import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const ledger = resolve(process.argv[3] ?? '../design/pptx-relationship-coverage.tsv');
const load = (name, path) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', name, 'dist', path)));
const { createPptxDocumentSession } = await load('growth.document.pptx', 'engine/pptxRuntime/session.js');
const { inspectOoxmlRelationshipGraph, updateOoxmlRelationships } = await load('document', 'opc/ooxml/relationships.js');
const { readOoxmlArchive, writeArchiveText } = await load('document', 'opc/opc/package.js');
const [header, ...lines] = readFileSync(ledger, 'utf8').trimEnd().split('\n');
const fields = header.split('\t');
const rows = lines.map(line => Object.fromEntries(line.split('\t').map((value, index) => [fields[index], value])));
const material = 'reference/payload/witness.xml';
const source = 'reference/format/owner.xml';

test('PPTX-V002 registers and checks positive and broken native OPC reference cases for each exact URI', () => {
  assert.equal(new Set(rows.map(row => row.type)).size, rows.length);
  assert.ok(rows.length >= 97);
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

test('PPTX-V002 witnesses use original package relationships and survive rendering and native background changes', () => {
  const fixturesWithReferences = Map.groupBy(rows.filter(row => row.fixture), row => row.fixture);
  assert.ok([...fixturesWithReferences.values()].flat().length >= 50);
  for (const [name, references] of fixturesWithReferences) {
    const bytes = readFileSync(join(fixtures, name));
    const sourceParts = readOoxmlArchive(bytes);
    const assertWitnesses = session => {
      for (const row of references) {
        const report = session.inspectPackage({ section: 'relationships', query: row.type });
        const inspection = report.rows.find(relationship => relationship.key === row.id && relationship.detail.part === row.relationships)
          ?? session.inspectPackage({ section: 'relationships', query: row.id }).rows
            .find(relationship => relationship.key === row.id && relationship.detail.part === row.relationships);
        assert.ok(inspection, [name, row.relationships, row.id].join(' '));
        assert.deepEqual([inspection.detail.type, inspection.detail.target, inspection.detail.mode], [row.type, row.target, row.actualMode], row.type);
        if (row.actualMode === 'Internal') {
          assert.ok(session.readPart(inspection.detail.resolvedTarget), row.type);
          assert.equal(inspection.detail.diagnostic, undefined, row.type);
        }
      }
    };
    const session = createPptxDocumentSession(name, bytes);
    try {
      assertWitnesses(session);
      const slide = session.preview().presentation.slides[0];
      assert.ok(slide.id && slide.elements.length, name);
      const signed = session.inspectPackage({ section: 'signatures' }).signatureState === 'present';
      if (!signed) {
        const status = session.apply({ kind: 'presentation.setSlideBackground', slideId: slide.id, background: { color: '#B9D4E3' } });
        assert.equal(status.changed, true, name);
        assert.equal(session.state().legacyFallbackCount, 0, name);
      }
      const saved = session.save();
      const resultParts = readOoxmlArchive(saved);
      for (const { relationships } of references) assert.deepEqual(resultParts.get(relationships), sourceParts.get(relationships), relationships);
      const reopened = createPptxDocumentSession(name, saved);
      try {
        assertWitnesses(reopened);
        if (!signed) assert.equal(reopened.preview().presentation.slides[0].background.fill.color, '#B9D4E3', name);
      } finally { reopened.close() }
    } finally { session.close() }
  }
});
