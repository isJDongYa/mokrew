// Verification of bounded secondary diagnostics after a strict PPTX open failure.
import assert from 'node:assert/strict';
import { channel } from 'node:diagnostics_channel';
import { readFileSync } from 'node:fs';
import { basename, dirname, join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { cases } from './pptx-handoff-diagnostic-samples.mjs';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixtures = resolve(process.argv[2] ?? join(process.env.MOKREW_TEST1_DIR ?? '../../test_echo_code/test1',
  '__echoink_document_fixtures__', 'pptx'));
const controls = process.argv[3] ?? process.env.MOKREW_PPTX_EXTERNAL_CONTROLS;
assert(controls, 'Provide independently saved External controls');
const load = (pkg, path) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', pkg, 'dist', path)));
const pptx = path => load('growth.document.pptx', 'engine/pptxRuntime/' + path);
const { parsePptxDocument, openPptxDocument } = await pptx('parser/document.js');
const { locateMissingCommentReferences, PPTX_MODERN_COMMENTS_RELATIONSHIP } = await pptx('presentation/modernComments.js');
const { finishSteps, runCancellableSteps } = await pptx('workSteps.js');
const { readOoxmlArchive, writeOoxmlArchive, readArchiveText, withOoxmlReadBudget } = await load('document', 'opc/opc/package.js');
const { parseOoxmlXml } = await load('document', 'opc/ooxml/xmlAst.js');
const external = key => readFileSync(join(controls, key + '.pptx'));
const original = key => readFileSync(join(fixtures, cases.find(([id]) => id === key)[1]));
const failure = input => {
  try { parsePptxDocument(input) }
  catch (error) { assert.equal(error.diagnostic.code, 'broken-relationship'); return error }
  assert.fail('The malformed document was accepted');
};

test('display messages identify only the first affected relationships', async () => {
  for (const [key] of cases) {
    const bytes = external(key);
    const error = failure(bytes);
    const message = error.message;
    assert(message.includes('[' + error.diagnostic.location.relationshipId + ']'));
    assert.equal(error.diagnostic.message, message);
    if (key === 'P099' || key === 'P144') assert.match(message, /slide1\.xml.*\[rId5\].*slide2\.xml \[rId4\]$/u);
    if (key === 'P115') assert.match(message, /slide103\.xml.*drawing35\.xml.*52 relationships.*\[rId5\]$/u);
    if (key === 'P124') assert.match(message, /chartEx1\.xml\.rels.*external Target missing or empty.*\[rId1\]$/u);
    await assert.rejects(openPptxDocument(bytes, { signal: new AbortController().signal }), other => {
      assert.deepEqual(other.diagnostic, error.diagnostic);
      return true;
    });
  }
});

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
  const complete = failure(external('P099'));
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
  const compressed = external('P124'), first = failure(external('P144')).cause;
  for (const [bytes, field, limit] of [[compressed, 'maxExpandedBytes', 256], [external('P099'), 'maxDepth', 2],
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
  const first = failure(external('P099')).cause;
  let visited = 0;
  const marker = new Error('stop reading the diagnostic sample');
  const steps = locateMissingCommentReferences(first, slides, 0, undefined, path => {
    visited++;
    controller.abort(marker);
    return parseOoxmlXml('<root/>', path).children[0];
  });
  await assert.rejects(runCancellableSteps(steps, signal), error => error === marker);
  assert.equal(visited, 1);
  const raw = external('P124');
  await assert.rejects(openPptxDocument(raw, { signal }), error => error === marker);
  assert.throws(() => parsePptxDocument(raw, { signal }), error => error === marker);
});

test('external references are never opened or echoed, and malformed identifiers stay out of the message', () => {
  const marker = 'example.invalid/diagnostic-only';
  const parts = readOoxmlArchive(external('P099'));
  const rel = 'ppt/slides/_rels/slide1.xml.rels';
  const xml = readArchiveText(parts, rel);
  const edited = xml.replace('Target="../comments/modernComment1.xml"', 'TargetMode="External" Target="https://' + marker + '"');
  assert.notEqual(edited, xml);
  parts.set(rel, Buffer.from(edited));
  const chart = readOoxmlArchive(external('P124'));
  const chartRel = 'ppt/charts/_rels/chartEx1.xml.rels';
  const chartXml = readArchiveText(chart, chartRel);
  const events = [];
  const record = () => events.push('request');
  const channels = ['net.client.socket', 'http.client.request.start', 'undici:request:create'].map(channel);
  for (const item of channels) item.subscribe(record);
  try {
    const result = failure(writeOoxmlArchive(parts));
    assert(!JSON.stringify(result.diagnostic).includes(marker));
    assert(!Object.hasOwn(result.diagnostic.location, 'target'));
    for (const id of ['r'.repeat(65), 'https://' + marker]) {
      chart.set(chartRel, Buffer.from(chartXml.replace('Id="rId1"', 'Id="' + id + '"')));
      const error = failure(writeOoxmlArchive(chart));
      assert(!error.message.includes(id));
      assert.equal(error.diagnostic.location.relationshipId, id);
    }
  } finally {
    for (const item of channels) item.unsubscribe(record);
  }
  assert.deepEqual(events, []);
});

