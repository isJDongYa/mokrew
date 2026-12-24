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
// Confirm authored attribute paths, escaped source text, and line and column offsets before and after an edit.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { installed } from './document-check.mjs';
import { changedParts, sha256 } from './pptx-external-agent-roundtrip.mjs';
import { open, readOoxmlArchive } from './pptx-checks/support/declaration-imports.mjs';
import { sourceAttributes } from './pptx-checks/support/source-attributes.mjs';
import { declarationSamples } from './pptx-checks/support/declaration-samples.mjs';
import { applyWithHistory, archiveModes, editions, writeCopy } from './pptx-checks/support/native-edits.mjs';

const { writeOoxmlArchive, writeArchiveText } = await installed('document/dist/opc/opc/package.js');
const { decodeOoxmlXmlSource } = await installed('document/dist/opc/ooxml/xmlAst.js');
const { output, fixtures, sample, catalog } = declarationSamples('source-attributes');
const sources = catalog('源包与编译').records;
const selected = sources.filter(row => /^regressions\/xsd-(declarations|specialized-owners|vml-completion)\/.+\.pptx$/.test(row.name));
assert.equal(selected.length, 35);
const metadata = new Map();
for (const { name } of selected) {
  const file = name.replace(/\.pptx$/, '.json');
  metadata.set(file, sha256(readFileSync(join(fixtures, file))));
}
const manifest = [...metadata].sort(([a], [b]) => a < b ? -1 : a > b ? 1 : 0);
assert.equal(sha256(Buffer.from(manifest.map(([, hash]) => hash).join(''))),
  '3b01ad150d39d2f0d63d0c1fbe3cb4c597e0f9c90024fa798faa8745f3f17c56');
const record = (key, data) => writeFileSync(join(output, key + '.json'), JSON.stringify(data) + '\n');
record('metadata', Object.fromEntries(manifest));

async function schemas(session, id) {
  const results = [];
  for (const edition of editions) {
    const report = await session.validateSchema({ edition, purpose: 'source' });
    assert.ok(report.checkedParts > 0);
    if (id === 'P208') {
      assert.equal(report.invalidParts, 1);
      assert.equal(report.issueCount, 1);
      const [issue] = report.issues;
      assert.deepEqual([issue.part, issue.relationshipId, issue.target, issue.targetMode,
        issue.code, issue.origin, issue.xpath], ['package/hall/_rels/inspection.xml.rels', 'invalidExampleUri',
        'https://example.com/a%Q0', 'External', 'invalid-target-uri', 'inherited', '/Relationships/Relationship[5]/@Target']);
    } else if (id === 'P198' && edition === 'iso-2026') {
      assert.equal(report.invalidParts, 1);
      assert.equal(report.issueCount, 2);
      assert.deepEqual(report.issues.map(issue => [issue.part, issue.xpath, issue.origin,
        issue.detail.match(/attribute '([^']+)' is not allowed/)[1]]),
        ['rot', 'spcFirstLastPara'].map(name => ['ppt/theme/theme1.xml',
          '/a:theme/a:objectDefaults/a:spDef/a:bodyPr', 'inherited', name]));
    } else {
      assert.equal(report.invalidParts, 0, JSON.stringify(report.issues.slice(0, 3)));
      assert.equal(report.issueCount, 0);
    }
    results.push({ edition, parts: report.checkedParts, issues: report.issues });
  }
  return results;
}

async function correctedControl(bytes, expected) {
  const part = 'package/hall/_rels/inspection.xml.rels';
  const archive = readOoxmlArchive(bytes);
  const original = decodeOoxmlXmlSource(archive.get(part));
  const invalid = 'https://example.com/a%Q0';
  assert.equal(original.split(invalid).length, 2);
  writeArchiveText(archive, part, original.replace(invalid, 'https://example.com/a%20'));
  const control = writeOoxmlArchive(archive);
  assert.deepEqual(changedParts(bytes, control), [part]);
  const session = open(join(output, 'uri-control.pptx'), control);
  try {
    const validation = await schemas(session, 'control');
    assert.deepEqual(sourceAttributes(session, expected).map(i => i.value), expected.map(i => i.value));
    return { sha256: sha256(control), validation };
  } finally { session.close() }
}

const completed = [];
for (const { id, name, hash } of selected) {
  test('Exact schema source locations ' + id, async () => {
    const archived = JSON.parse(readFileSync(join(fixtures, name.replace(/\.pptx$/, '.json')), 'utf8'));
    const bytes = sample(name);
    assert.equal(sha256(bytes), hash);
    assert.equal(archived.sha256, hash);
    assert.equal(archived.file, '__echoink_document_fixtures__/pptx/' + name);
    if (archived.seed) {
      const seed = sources.find(row => '__echoink_document_fixtures__/pptx/' + row.name === archived.seed);
      assert.equal(sha256(sample(seed.name)), archived.seedSha256);
      assert.equal(seed.hash, archived.seedSha256);
    } else {
      const image = readOoxmlArchive(bytes).get(archived.fallbackImagePart);
      assert.equal(sha256(image), archived.fallbackImageSha256);
    }
    const session = open(join(fixtures, name), bytes);
    try {
      const initial = await schemas(session, id);
      const control = id === 'P208' ? await correctedControl(bytes, archived.observations) : undefined;
      const observations = sourceAttributes(session, archived.observations);
      const { slides } = session.ast().presentation;
      const page = slides.find(s => !observations.some(item => item.part === s.partPath)) ?? slides.at(-1);
      const action = { kind: 'presentation.setSlideHidden', slideId: page.id, hidden: !page.hidden };
      applyWithHistory(session, action);
      assert.equal(session.ast().presentation.slides.find(s => s.id === page.id).hidden, action.hidden);
      assert.deepEqual(sourceAttributes(session, archived.observations).map(i => i.value), observations.map(i => i.value));
      const copies = [];
      for (const mode of archiveModes) {
        const file = id + '-' + mode + '.pptx', path = join(output, file);
        const saved = writeCopy(session, path, mode, page.partPath);
        assert.deepEqual(changedParts(bytes, saved), [page.partPath]);
        const cold = open(path, saved);
        try {
          assert.equal(cold.ast().presentation.slides.find(s => s.id === page.id).hidden, action.hidden);
          const checked = await schemas(cold, id);
          const corrected = id === 'P208' ? await correctedControl(saved, archived.observations) : undefined;
          assert.deepEqual(checked, initial);
          const after = sourceAttributes(cold, archived.observations);
          for (const [i, item] of after.entries()) {
            for (const prop of ['part', 'owner', 'attribute', 'path', 'raw', 'value', 'quote', 'lexical']) {
              assert.equal(item[prop], observations[i][prop], prop);
            }
          }
          const offsets = after.map(({ line, column, position, end }) => ({ line, column, position, end }));
          copies.push({ mode, file, sha256: sha256(saved), checked, corrected, offsets });
        } finally { cold.close() }
      }
      record(id, { id, name, hash, initial, control, observations, action, changed: page.partPath, copies });
      completed.push(...observations);
    } finally { session.close() }
  });
}

test('Authored source paths and inputs retain their identities', () => {
  assert.equal(completed.length, 1278);
  assert.equal(new Set(completed.map(item => JSON.stringify(item.key))).size, 1276);
  assert.equal(completed.filter(i => i.queryLength > 512).length, 454);
  for (const [file, sha] of metadata) assert.equal(sha256(readFileSync(join(fixtures, file))), sha);
  for (const { name, hash } of selected) assert.equal(sha256(sample(name)), hash);
  record('summary', { files: selected.length, copies: selected.length * archiveModes.length, observations: completed.length,
    longQueries: completed.filter(x => x.queryLength > 512).length, largestQuery: Math.max(...completed.map(x => x.queryLength)),
    pagedValues: completed.filter(x => x.chunks > 1).length, pagedCandidates: completed.filter(x => x.candidates > 7).length });
});
