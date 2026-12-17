// The External controls are actual resaved files. Pass a directory containing
// P099.pptx, P115.pptx, P124.pptx and P144.pptx, not the original fixtures.
import { cases } from './pptx-handoff-diagnostic-samples.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixtures = resolve(process.argv[2] ?? join(process.env.MOKREW_TEST1_DIR ?? '../../test_echo_code/test1',
  '__echoink_document_fixtures__', 'pptx'));
const controls = process.argv[3] ?? process.env.MOKREW_PPTX_EXTERNAL_CONTROLS;
const output = resolve(process.argv[4] ?? 'dist/test-results/pptx-handoff-diagnostics');
assert(controls, 'Pass the independently resaved External controls as the second argument');
const api = (pkg, file) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', pkg, 'dist', file)));
const { createPptxDocumentSession } = await api('growth.document.pptx', 'engine/pptxRuntime/session.js');
const { openPptxDocument, parsePptxDocument } = await api('growth.document.pptx', 'engine/pptxRuntime/parser/document.js');
const { readOoxmlArchive, writeOoxmlArchive, readArchiveText } = await api('document', 'opc/opc/package.js');
const hash = input => createHash('sha256').update(input).digest('hex');
const chartRelations = 'ppt/charts/_rels/chartEx1.xml.rels';

async function rejection(bytes) {
  let diagnostic;
  const verify = error => {
    assert.equal(error.name, 'PptxParseError');
    assert.equal(error.diagnostic.code, 'broken-relationship');
    assert(Object.isFrozen(error.diagnostic));
    assert(Object.isFrozen(error.diagnostic.location));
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
  test(key + ' reads the original, identifies External relationship damage and rejects the resave', async () => {
    const sourcePath = join(fixtures, name), savedPath = join(controls, key + '.pptx');
    const original = readFileSync(sourcePath), saved = readFileSync(savedPath);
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
    if (key === 'P124') {
      assert.match(diagnostic.message, /external Target missing or empty/u);
      assert.deepEqual(diagnostic.location, { partPath: chartRelations, relationshipId: 'rId1' });
    } else if (key === 'P115') {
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
    assert.equal(hash(readFileSync(sourcePath)), originalSha);
    assert.equal(hash(readFileSync(savedPath)), savedSha);
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, key + '.json'), JSON.stringify({
      key, originalSha, savedSha, originalSlides: count, unchangedSave: true, diagnostic,
    }, null, 2) + '\n');
  });
}

test('a later paired comment is not reported as missing', async () => {
  const parts = readOoxmlArchive(readFileSync(join(fixtures, cases[0][1])));
  const path = 'ppt/slides/slide1.xml';
  const before = readArchiveText(parts, path);
  const after = before.replace(/<p188:commentRel [^>]*\/>/u, '');
  assert.notEqual(after, before);
  parts.set(path, Buffer.from(after));
  const result = await rejection(writeOoxmlArchive(parts));
  assert.deepEqual(result.missingCommentReferences, [{ partPath: path, relationshipId: 'rSlideReview' }]);
});

test('incomplete external relationships never disclose their target in rejection details', async () => {
  const parts = readOoxmlArchive(readFileSync(join(controls, 'P124.pptx')));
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
