// Confirm authored attribute paths, escaped source text, and line and column offsets before and after an edit.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { installed } from './document-check.mjs';
import { changedParts, sha256 } from './pptx-external-agent-roundtrip.mjs';
import { open, readOoxmlArchive } from './pptx-checks/support/declaration-imports.mjs';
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

function exactValue(session, request, detail) {
  let { raw, value } = detail, page = detail;
  let chunks = 1;
  while (page.rawNextOffset !== undefined || page.valueNextOffset !== undefined) {
    const next = session.inspectPackage({ ...request,
      sourceRawOffset: page.rawNextOffset ?? page.rawLength, sourceValueOffset: page.valueNextOffset ?? page.valueLength });
    assert.equal(next.total, 1);
    page = next.rows[0].detail;
    assert.equal(page.rawOffset, raw.length);
    assert.equal(page.valueOffset, value.length);
    assert.ok(page.raw.length + page.value.length);
    raw += page.raw;
    value += page.value;
    chunks++;
  }
  if (chunks > 1) {
    assert.equal(raw.length, detail.rawLength);
    assert.equal(value.length, detail.valueLength);
  }
  return { raw, value, chunks };
}

function attributes(session, expected) {
  const sources = new Map(), groups = new Map();
  return expected.map(({ part, owner, attribute, path, value, key }) => {
    const query = 'name=' + attribute + ' parent=' + owner;
    const request = { section: 'source-attributes', part, query, pageSize: 7 };
    const group = part + '\n' + query;
    if (!groups.has(group)) {
      const records = [];
      let total;
      do {
        const page = session.inspectPackage({ ...request, offset: records.length });
        total ??= page.total;
        assert.equal(total, page.total);
        assert.ok(page.rows.length);
        records.push(...page.rows);
      } while (records.length < total);
      assert.equal(records.length, total);
      groups.set(group, records);
    }
    const matches = groups.get(group).filter(({ detail }) => detail.name === attribute && detail.path === path);
    assert.equal(matches.length, 1, query);
    const precise = { ...request, query: query + ' path=' + path };
    const result = session.inspectPackage(precise);
    assert.equal(result.total, 1);
    const { detail } = result.rows[0];
    const preview = matches[0].detail;
    for (const prop of ['part', 'parent', 'name', 'path', 'position', 'end', 'quote', 'line', 'column', 'length']) {
      assert.equal(detail[prop], preview[prop]);
    }
    assert.deepEqual([detail.part, detail.parent, detail.name, detail.path], [part, owner, attribute, path]);
    const resolved = exactValue(session, precise, detail);
    assert.equal(resolved.value, value);
    assert.equal(detail.valueLength, resolved.value.length);
    assert.equal(detail.rawLength, resolved.raw.length);
    const first = text => text.slice(0, 768).replace(/[\uD800-\uDBFF]$/, '');
    assert.equal(preview.raw, first(resolved.raw));
    assert.equal(preview.value, first(resolved.value));
    assert.equal(!!preview.truncated, preview.raw !== resolved.raw || preview.value !== resolved.value);
    assert.match(detail.quote, /^['"]$/);
    if (!sources.has(part)) sources.set(part, decodeOoxmlXmlSource(session.readPart(part)));
    const text = sources.get(part);
    const lexical = text.slice(detail.position, detail.end);
    assert.ok(lexical.endsWith(detail.quote + resolved.raw + detail.quote));
    const prior = text.slice(0, detail.position).split(/\r\n|[\r\n]/);
    assert.deepEqual([detail.line, detail.column], [prior.length, prior.at(-1).length + 1]);
    return { key, part, owner, attribute, path, ...resolved, quote: detail.quote, lexical,
      line: detail.line, column: detail.column, position: detail.position, end: detail.end,
      queryLength: precise.query.length, candidates: groups.get(group).length };
  });
}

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
    assert.deepEqual(attributes(session, expected).map(i => i.value), expected.map(i => i.value));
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
      const observations = attributes(session, archived.observations);
      const { slides } = session.ast().presentation;
      const page = slides.find(s => !observations.some(item => item.part === s.partPath)) ?? slides.at(-1);
      const action = { kind: 'presentation.setSlideHidden', slideId: page.id, hidden: !page.hidden };
      applyWithHistory(session, action);
      assert.equal(session.ast().presentation.slides.find(s => s.id === page.id).hidden, action.hidden);
      assert.deepEqual(attributes(session, archived.observations).map(i => i.value), observations.map(i => i.value));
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
          const after = attributes(cold, archived.observations);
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
