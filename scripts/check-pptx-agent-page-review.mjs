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
import { tree } from './document-check.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync, zipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-agent-page-review');
mkdirSync(output, {recursive:true});
const { createPptxDocumentSession: open } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const digest = bytes => createHash('sha256').update(bytes).digest('hex');
const mediaFixture = 'pptx-59-unsupported-media-and-poster.pptx';
const page = (doc, position) => doc.preview({ view:'pptx-agent-page', selector:{ page:position, width:320 } });
const check = (doc, selector) => doc.preview({ view:'pptx-agent-ast', selector }).pptx;
const preview = doc => page(doc,1).metadata.review.objects.filter(obj => obj.media);

test('AN-11 | static poster, embedded, unsupported container, missing and external media', () => {
  const archive = readFileSync(join(fixtures, mediaFixture));
  const doc = open(mediaFixture, archive);
  const [avi, mp4, external] = preview(doc).sort((a,b) => a.shapeId.localeCompare(b.shapeId));
  assert.equal(avi.media.playbackCheck,'unsupported-container');
  assert.equal(mp4.media.playbackCheck,'not-tested');
  assert.equal(external.media.source,'external');
  assert.equal(external.media.playbackCheck,'unavailable');
  for (const { media, selector } of [avi, mp4, external]) {
    const shape = check(doc, selector).shape;
    assert.equal(media.preview,'static-only');
    assert.equal(media.poster,'embedded');
    assert.equal(media.posterResourceId,'ppt/media/inspection-original.png');
    assert.equal(media.sourceRelationshipId,shape.media.sourceRelationshipId);
    assert.equal(media.resourceId,shape.resourceId);
    assert.deepEqual(media.trim,shape.media.trim);
    assert.deepEqual(media.playback,shape.media.playback);
  }
  const parts = unzipSync(archive);
  // Keep the package graph consistent but remove the playback binding from
  // this shape. A dangling internal relationship is a parser error instead.
  const part = 'ppt/slides/slide1.xml';
  parts[part] = Buffer.from(Buffer.from(parts[part]).toString().replace(' r:link="rIdClassicAVI"',''));
  const broken = open(mediaFixture,zipSync(parts));
  const missing = preview(broken).find(item => item.shapeId === avi.shapeId);
  assert.equal(missing.media.source,'missing');
  assert.equal(missing.media.playbackCheck,'unavailable');
  assert.equal(missing.media.poster,'embedded');
  broken.close();
  doc.close();
});

test('AG-09 | replay each reported limitation against the same pinned Agent AST', () => {
  const names = readdirSync(fixtures,{ recursive:true }).filter(name => /\.(ppt[xm]|pps[xm]|pot[xm])$/iu.test(name)).sort();
  const include = process.env.MOKREW_PPTX_PAGE_CORPUS;
  const selected = include ? JSON.parse(readFileSync(include,'utf8')).records.map(row => row.name)
    : [mediaFixture, ...names.filter(name => /^pptx-(02|07|23|32|49|55|67|81)-/u.test(name))];
  const records = [];
  for (const name of selected) {
    const doc = open(name,readFileSync(join(fixtures,name)));
    const before = doc.ast(), state = doc.state();
    for (const [index, slide] of before.presentation.slides.entries()) {
      const { metadata, bytes, snapshot, revision } = page(doc,index + 1);
      const { review, limitations, failureCount, unchecked, sha256 } = metadata;
      const label = name + '#' + (index + 1);
      assert.equal(metadata.slideId, slide.id, label);
      assert.equal(sha256, digest(bytes), label);
      assert.equal(revision,0);
      assert.equal(review.visualFidelityVerified,false);
      assert.equal(review.requiresAstReview,true);
      assert.deepEqual(review.unchecked,unchecked);
      assert.equal(review.status,failureCount ? 'failed-objects' : limitations.length ? 'limited' : 'unchecked');
      assert.equal(review.truncated,false, label);
      assert.deepEqual(new Set(review.objects.map(object => object.issue)),new Set(limitations),label);
      for (const object of review.objects) {
        let response;
        try { response = check(doc, { ...object.selector,snapshot }); }
        catch (e) { throw new Error(label + ' ' + JSON.stringify(object) + ': ' + e.message,{cause:e}); }
        assert.equal(response.scope,object.selector.scope,label);
        if (object.selector.shapeId) assert.equal(response.shape.shapeId,object.shapeId,label);
        if (object.media) assert.equal(response.shape.media.playbackCheck,object.media.playbackCheck,label);
      }
      records.push({name, page:index+1, slideId:slide.id, sha256, status:review.status, failureCount, limitations,
        targets:review.objects.map(item => item.selector)});
    }
    assert.equal(doc.ast(),before);
    assert.deepEqual(doc.state(),state);
    assert.equal(doc.lastCompilation(),undefined);
    doc.close();
  }
  assert.ok(records.some(row => row.status === 'limited'));
  writeFileSync(join(output,'page-review.json'),JSON.stringify(records,null,2) + '\n');
  console.log({files:selected.length, pages:records.length, limited:records.filter(row => row.status === 'limited').length,
    failures:records.filter(row => row.failureCount > 0).length, selectors:records.reduce((n,row) => n + row.targets.length,0)});
});
