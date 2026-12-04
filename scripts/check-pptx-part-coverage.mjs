import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const runtime = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const ledger = resolve(process.argv[3] ?? '../design/pptx-part-coverage.tsv');
const artifacts = resolve(process.argv[4] ?? 'dist/test-results/pptx-part-coverage');
const load = (name, path) => import(pathToFileURL(join(runtime, 'node_modules/@mokrew', name, 'dist', path)));
const { createPptxDocumentSession } = await load('growth.document.pptx', 'engine/pptxRuntime/session.js');
const { decodeOoxmlXmlSource, parseOoxmlXml } = await load('document', 'opc/ooxml/xmlAst.js');
const { readOoxmlArchive } = await load('document', 'opc/opc/package.js');
const raw = file => readFileSync(join(fixtures, file));
const [head, ...body] = readFileSync(ledger, 'utf8').trimEnd().split('\n');
const fields = head.split('\t');
const rows = body.map(line => Object.fromEntries(line.split('\t').map((value, index) => [fields[index], value])));
const witnesses = Map.groupBy(rows, row => row.fixture);
const fixtureHash = bytes => createHash('sha256').update(bytes).digest('hex');
const color = '#B9D4E3';

function verify(session, registrations) {
  const overview = session.inspectPackage({ section: 'overview' }).rows[0].detail;
  for (const row of registrations) {
    assert.equal(overview.family, row.profile.toLowerCase(), row.role);
    const available = session.inspectPackage({ section: 'relationships', query: row.id });
    const ref = available.rows.find(found => found.key === row.id && found.detail.part === row.relationships);
    assert.ok(ref, row.role + ': actual relationship ' + row.id);
    assert.deepEqual([ref.detail.source, ref.detail.mode, ref.detail.type, ref.detail.resolvedTarget, ref.detail.diagnostic],
      [row.owner, 'Internal', row.type, row.target, undefined], row.role);
    const declared = session.inspectPackage({ section: 'parts', query: row.target }).rows.find(found => found.key === row.target);
    assert.equal(declared.detail.contentType, row.contentType, row.role);
    const root = parseOoxmlXml(decodeOoxmlXmlSource(session.readPart(row.target)), row.target).children.find(node => node.kind === 'element');
    assert.equal('{' + root.name.namespaceUri + '}' + root.name.localName, row.root, row.role);
  }
}

test('PPTX-V001 registers all 13 official PresentationML part roles with physically present targets', () => {
  assert.deepEqual([...new Set(rows.map(row => row.strictClause))].sort(),
    Array.from({ length: 13 }, (_, index) => '13.3.' + (index + 1)).sort());
  assert.equal(new Set(rows.map(row => row.role)).size, 13);
  assert.ok(rows.some(row => row.profile === 'Strict'));
  assert.ok(rows.some(row => row.profile === 'Transitional'));
  for (const [name, registrations] of witnesses) {
    const original = raw(name);
    assert.ok(registrations.every(row => row.sha256 === fixtureHash(original)), name);
    const session = createPptxDocumentSession(name, original);
    try {
      verify(session, registrations);
      const old = session.preview({ resourceUrlBuilder: name => 'fixture:' + name });
      const slide = session.ast().presentation.slides[0];
      assert.ok(old.presentation.slides[0].elements.length, name);
      assert.equal(session.apply({ kind: 'presentation.setSlideBackground', slideId: slide.id, background: { color } }).changed, true);
      assert.equal(session.ast().presentation.slides[0].background.fill.color, color);
      assert.equal(session.state().legacyFallbackCount, 0);
      const bytes = session.save();
      const after = readOoxmlArchive(bytes);
      const before = readOoxmlArchive(original);
      assert.equal(before.size, after.size, name);
      for (const [part, value] of before) if (part !== slide.partPath) assert.deepEqual(after.get(part), value, part);
      const reopened = createPptxDocumentSession(name, bytes);
      try {
        verify(reopened, registrations);
        const displayed = reopened.preview({ resourceUrlBuilder: name => 'fixture:' + name });
        assert.equal(displayed.presentation.slides[0].background.fill.color, color, name);
      } finally { reopened.close() }
      mkdirSync(artifacts, { recursive: true });
      writeFileSync(join(artifacts, name), bytes);
    } finally { session.close() }
  }
});
