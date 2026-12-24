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
import { join } from 'node:path';
import { test } from 'node:test';
import { installed } from './document-check.mjs';
import { session as runtime } from './pptx-checks/support/deck.mjs';
import { designSamples } from './pptx-checks/support/design-samples.mjs';
import { sha256 as fixtureHash } from './pptx-external-agent-roundtrip.mjs';
import { applyWithHistory, archiveModes, writeCopy } from './pptx-checks/support/native-edits.mjs';

const { read:raw, output, table } = designSamples('part-coverage');
const { createPptxDocumentSession } = await runtime();
const { decodeOoxmlXmlSource, parseOoxmlXml } = await installed('document/dist/opc/ooxml/xmlAst.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
const rows = table('pptx-part-coverage.tsv');
const witnesses = Map.groupBy(rows, row => row.fixture);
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
  assert.equal(rows.length,20);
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
      applyWithHistory(session, { kind:'presentation.setSlideBackground', slideId:slide.id, background:{color} });
      assert.equal(session.ast().presentation.slides[0].background.fill.color, color);
      const before = readOoxmlArchive(original);
      for (const mode of archiveModes) {
        const path=join(output, mode + '-' + slide.id + '-' + registrations[0].sha256 + '.pptx');
        const bytes=writeCopy(session,path,mode,slide.partPath);
        const after=readOoxmlArchive(bytes);
        assert.equal(before.size, after.size, name);
        for (const [part, value] of before) if (part !== slide.partPath) assert.deepEqual(after.get(part), value, part);
        const reopened = createPptxDocumentSession(path, bytes);
        try {
          verify(reopened, registrations);
          const displayed = reopened.preview({ resourceUrlBuilder: name => 'fixture:' + name });
          assert.equal(displayed.presentation.slides[0].background.fill.color, color, name);
        } finally { reopened.close() }
      }
    } finally { session.close() }
  }
});
