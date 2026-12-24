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
// Compare the source fixtures with independently saved static controls.
import assert from 'node:assert/strict';
import { channel } from 'node:diagnostics_channel';
import { readFileSync, writeFileSync } from 'node:fs';
import { basename, dirname, join, resolve } from 'node:path';
import { after, test } from 'node:test';
import { installed } from './document-check.mjs';
import { decks, session } from './pptx-checks/support/deck.mjs';
import { sha256 as hash } from './pptx-external-agent-roundtrip.mjs';
import { cases } from './pptx-handoff-diagnostic-samples.mjs';

assert(process.argv[2], 'Pass the directory containing the four saved controls');
const controls = resolve(process.argv[2]);
const { read: sample, build, output } = decks('control-diagnostics');
const { createPptxDocumentSession } = await session();
const pptx = path => installed('growth.document.pptx/dist/engine/pptxRuntime/' + path);
const { openPptxDocument, parsePptxDocument } = await pptx('parser/document.js');
const { locateMissingCommentReferences, PPTX_MODERN_COMMENTS_RELATIONSHIP } = await pptx('presentation/modernComments.js');
const { finishSteps, runCancellableSteps } = await pptx('workSteps.js');
const { readOoxmlArchive, writeOoxmlArchive, readArchiveText, withOoxmlReadBudget } = await installed('document/dist/opc/opc/package.js');
const { parseOoxmlXml } = await installed('document/dist/opc/ooxml/xmlAst.js');

const resaved = key => readFileSync(join(controls, key + '.pptx'));
const original = key => sample(cases.find(([id]) => id === key)[1]);
after(() => {
  for (const [key, name, , originalSha, savedSha] of cases) {
    assert.equal(hash(sample(name)), originalSha);
    assert.equal(hash(resaved(key)), savedSha);
  }
});

const chartRelations = 'ppt/charts/_rels/chartEx1.xml.rels';

async function rejection(bytes) {
  let diagnostic;
  const verify = error => {
    assert.equal(error.name, 'PptxParseError');
    assert.equal(error.diagnostic.code, 'broken-relationship');
    assert(Object.isFrozen(error.diagnostic));
    assert(Object.isFrozen(error.diagnostic.location));
    assert.equal(error.message, error.diagnostic.message);
    diagnostic ??= error.diagnostic;
    assert.deepEqual(error.diagnostic, diagnostic);
    return true;
  };
  assert.throws(() => parsePptxDocument(bytes), verify);
  await assert.rejects(openPptxDocument(bytes, { signal: new AbortController().signal }), verify);
  assert.throws(() => createPptxDocumentSession('handoff.pptx', bytes), verify);
  return diagnostic;
}

for (const [key, name, count, originalSha, savedSha] of cases) {
  test(key + ' reads the original, identifies a broken relationship and rejects the resave', async () => {
    const original = sample(name), saved = resaved(key);
    assert.equal(hash(original), originalSha);
    assert.equal(hash(saved), savedSha);
    const doc = createPptxDocumentSession(key + '.pptx', original);
    try {
      const { slides } = doc.ast().presentation;
      assert.equal(slides.length, count);
      if (key === 'P099' || key === 'P144') assert(slides.every(slide => slide.modernComments.length));
      if (key === 'P124') {
        const chart = slides[1].elements.find(item => item.type === 'chart' && item.id === '5');
        assert.deepEqual(chart.plots[1].series[0].values, [20, 42, 62, 85]);
      }
      if (key === 'P115') assert(slides[0].elements.find(item => item.id === '31')?.diagram?.parts.data);
      assert.equal(hash(doc.save()), originalSha);
    } finally { doc.close() }

    const diagnostic = await rejection(saved);
    assert(diagnostic.message.includes('[' + diagnostic.location.relationshipId + ']'));
    if (key === 'P124') {
      assert.match(diagnostic.message, /chartEx1\.xml\.rels.*external Target missing or empty.*\[rId1\]$/u);
      assert.deepEqual(diagnostic.location, { partPath: chartRelations, relationshipId: 'rId1' });
    } else if (key === 'P115') {
      assert.match(diagnostic.message, /slide103\.xml.*drawing35\.xml.*52 relationships.*\[rId5\]$/u);
      assert.equal(diagnostic.missingTargetCount, 52);
      assert.equal(diagnostic.missingTargets.length, 52);
      assert.equal(new Set(diagnostic.missingTargets.map(item => item.resolvedTarget)).size, 52);
      const parts = readOoxmlArchive(saved);
      for (const item of diagnostic.missingTargets) {
        assert.match(item.resolvedTarget, /^ppt\/diagrams\/drawing\d+\.xml$/u);
        assert(!parts.has(item.resolvedTarget));
        assert(parts.has(item.sourcePart) && parts.has(item.partPath));
      }
    } else {
      assert.match(diagnostic.message, /slide1\.xml.*\[rId5\].*slide2\.xml \[rId4\]$/u);
      assert.match(diagnostic.message, /0 references, 1 relationships/u);
      assert.deepEqual(diagnostic.location, {
        partPath: 'ppt/slides/slide1.xml', relationshipId: 'rId5', target: '../comments/modernComment1.xml',
      });
      assert.deepEqual(diagnostic.missingCommentReferences, [
        { partPath: 'ppt/slides/slide1.xml', relationshipId: 'rId5' },
        { partPath: 'ppt/slides/slide2.xml', relationshipId: 'rId4' },
      ]);
      assert(Object.isFrozen(diagnostic.missingCommentReferences));
      assert(diagnostic.missingCommentReferences.every(Object.isFrozen));
    }
    writeFileSync(join(output, key + '.json'), JSON.stringify({
      build, key, originalSha, savedSha, originalSlides: count, unchangedSave: true, diagnostic,
    }, null, 2) + '\n');
  });
}

test('a later paired comment is not reported as missing', async () => {
  const parts = readOoxmlArchive(original('P099'));
  const path = 'ppt/slides/slide1.xml';
  const before = readArchiveText(parts, path);
  const after = before.replace(/<p188:commentRel [^>]*\/>/u, '');
  assert.notEqual(after, before);
  parts.set(path, Buffer.from(after));
  const result = await rejection(writeOoxmlArchive(parts));
  assert.deepEqual(result.missingCommentReferences, [{ partPath: path, relationshipId: 'rSlideReview' }]);
});

test('incomplete external relationships never disclose their target in rejection details', async () => {
  const parts = readOoxmlArchive(resaved('P124'));
  const original = readArchiveText(parts, chartRelations);
  const marker = 'local-address-marker.invalid';
  const target = 'https://' + marker + '/unused';
  for (const field of ['Id', 'Type']) {
    const replaced = original.replace('Target=""', 'Target="' + target + '"')
      .replace(new RegExp(' ' + field + '="[^"]+"', 'u'), '');
    assert(replaced.includes(target) && !replaced.includes(' ' + field + '='));
    parts.set(chartRelations, Buffer.from(replaced));
    const failure = await rejection(writeOoxmlArchive(parts));
    assert(failure.message.includes('external ' + field + ' missing or empty'));
    assert(!JSON.stringify(failure).includes(marker));
    assert.deepEqual(failure.location, { partPath: chartRelations, ...(field === 'Id' ? {} : { relationshipId: 'rId1' }) });
  }
});

const failure = input => {
  try { parsePptxDocument(input) }
  catch (error) { assert.equal(error.diagnostic.code, 'broken-relationship'); return error }
  assert.fail('The malformed document was accepted');
};

test('160 slides with orphaned comment links report only the first 128, in page order', () => {
  const { entries, ast } = parsePptxDocument(original('P115'));
  const parts = new Map(entries);
  const source = readOoxmlArchive(original('P099'));
  const thread = 'ppt/comments/thread1.xml';
  parts.set(thread, source.get(thread));
  const types = '[Content_Types].xml';
  parts.set(types, Buffer.from(readArchiveText(parts, types).replace('</Types>',
    '<Override PartName="/' + thread + '" ContentType="application/vnd.ms-powerpoint.comments+xml"/></Types>')));
  const expected = ast.presentation.slides.map(({ partPath }, i) => {
    const rels = join(dirname(partPath), '_rels', basename(partPath) + '.rels');
    const xml = readArchiveText(parts, rels);
    const relationshipId = 'rReview' + i;
    const ref = '<Relationship xmlns="http://schemas.openxmlformats.org/package/2006/relationships" Id="'
      + relationshipId + '" Type="' + PPTX_MODERN_COMMENTS_RELATIONSHIP + '" Target="/' + thread + '"/>';
    const edited = xml.replace(/<\/(?:[\w.-]+:)?Relationships>/u, end => ref + end);
    assert.notEqual(edited, xml);
    parts.set(rels, Buffer.from(edited));
    return { partPath, relationshipId };
  });
  assert.equal(expected.length, 160);
  const { diagnostic } = failure(writeOoxmlArchive(parts));
  assert.deepEqual(diagnostic.missingCommentReferences, expected.slice(0, 128));
  assert.match(diagnostic.message, /\[rReview0\].*\[rReview1\] and others$/u);
  assert(!diagnostic.message.includes('rReview2'));
});

const slides = Array.from({ length: 4 }, (_, i) => ({
  id: String(i + 256), partPath: 'ppt/slides/slide' + (i + 1) + '.xml',
  relationships: [{ id: 'rId' + (5 - i), type: PPTX_MODERN_COMMENTS_RELATIONSHIP }],
}));

test('a secondary XML failure never replaces the original unpaired comment error', () => {
  const complete = failure(resaved('P099'));
  const first = complete.cause;
  assert.equal(first.diagnostic.missingCommentReferences.length, 1);
  const broken = path => parseOoxmlXml('<root>', path);
  assert.strictEqual(finishSteps(locateMissingCommentReferences(first, slides, 0, undefined, broken)), first);
  const root = parseOoxmlXml('<root/>', 'ppt/slides/slide2.xml').children[0];
  let visited = 0;
  const result = finishSteps(locateMissingCommentReferences(first, slides, 0, undefined, path => {
    if (++visited === 2) return broken(path);
    return root;
  }));
  assert.equal(visited, 2);
  assert.equal(result.message, complete.message);
  assert.deepEqual(result.diagnostic.location, first.diagnostic.location);
  assert.deepEqual(result.diagnostic.missingCommentReferences, complete.diagnostic.missingCommentReferences);
});

test('read limits survive the diagnostic branches and still bound a secondary page', async () => {
  const compressed = resaved('P124'), first = failure(resaved('P144')).cause;
  for (const [bytes, field, limit] of [[compressed, 'maxExpandedBytes', 256], [resaved('P099'), 'maxDepth', 2],
    [original('P099'), 'maxRelationships', 1]]) {
    const limits = { [field]: limit };
    const expected = new RegExp('limit exceeded.*' + field, 'u');
    assert.throws(() => parsePptxDocument(bytes, { limits }), expected);
    await assert.rejects(openPptxDocument(bytes, { limits, signal: new AbortController().signal }), expected);
  }
  assert.throws(() => withOoxmlReadBudget({ limits: { maxDepth: 2 } }, () =>
    finishSteps(locateMissingCommentReferences(first, slides, 0, undefined, path =>
      parseOoxmlXml('<a><b><c><d/></c></b></a>', path)))), /XML depth limit exceeded.*slide2\.xml/u);
});

test('cancellation wins before open and during the secondary slide scan', async () => {
  const controller = new AbortController();
  const signal = controller.signal;
  const first = failure(resaved('P099')).cause;
  let visited = 0;
  const marker = new Error('stop reading the diagnostic sample');
  const steps = locateMissingCommentReferences(first, slides, 0, undefined, path => {
    visited++;
    controller.abort(marker);
    return parseOoxmlXml('<root/>', path).children[0];
  });
  await assert.rejects(runCancellableSteps(steps, signal), error => error === marker);
  assert.equal(visited, 1);
  const raw = resaved('P124');
  await assert.rejects(openPptxDocument(raw, { signal }), error => error === marker);
  assert.throws(() => parsePptxDocument(raw, { signal }), error => error === marker);
});

test('external references are never opened or echoed, and malformed identifiers stay out of the message', () => {
  const marker = 'example.invalid/diagnostic-only';
  const parts = readOoxmlArchive(resaved('P099'));
  const rel = 'ppt/slides/_rels/slide1.xml.rels';
  const xml = readArchiveText(parts, rel);
  const edited = xml.replace('Target="../comments/modernComment1.xml"', 'TargetMode="External" Target="https://' + marker + '"');
  assert.notEqual(edited, xml);
  parts.set(rel, Buffer.from(edited));
  const chart = readOoxmlArchive(resaved('P124'));
  const chartXml = readArchiveText(chart, chartRelations);
  const events = [];
  const record = () => events.push('request');
  const channels = ['net.client.socket', 'http.client.request.start', 'undici:request:create'].map(channel);
  for (const item of channels) item.subscribe(record);
  try {
    const result = failure(writeOoxmlArchive(parts));
    assert(!JSON.stringify(result.diagnostic).includes(marker));
    assert(!Object.hasOwn(result.diagnostic.location, 'target'));
    for (const id of ['r'.repeat(65), 'https://' + marker]) {
      chart.set(chartRelations, Buffer.from(chartXml.replace('Id="rId1"', 'Id="' + id + '"')));
      const error = failure(writeOoxmlArchive(chart));
      assert(!error.message.includes(id));
      assert.equal(error.diagnostic.location.relationshipId, id);
    }
  } finally {
    for (const item of channels) item.unsubscribe(record);
  }
  assert.deepEqual(events, []);
});
