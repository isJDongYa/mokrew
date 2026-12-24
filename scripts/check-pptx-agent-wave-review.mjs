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
// Static page and shape review of WAV assets. This does not play the media.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { basename, join, resolve } from 'node:path';
import { test } from 'node:test';
import { documentSamples, buildId, installed } from './document-check.mjs';
import { sha256 as hash } from './pptx-external-agent-roundtrip.mjs';
import { samples } from './pptx-external-wave-inputs.mjs';
import { nativeHandoffFixtures } from './pptx-handoff-fixtures.mjs';
import { session } from './pptx-checks/support/deck.mjs';

assert(process.argv[3], 'Pass a source and control manifest and a directory of saved files');
const [manifest, controls] = process.argv.slice(2).map(path => resolve(path));
const { fixtures, sample, output } = documentSamples('pptx', 'agent-wave-review');
const { createPptxDocumentSession: open } = await session();
const { pptxMediaDuration } = await installed('growth.document.pptx/dist/engine/pptxRuntime/ast/mediaDuration.js');
const { staticMediaReview } = await installed('growth.document.pptx/dist/engine/pptxRuntime/ast/agentPageReview.js');
const raw = readFileSync(manifest);
const pairs = JSON.parse(raw);
const report = { build: buildId(), controls: hash(raw), readings: [] };
const inputs = [];
for (const [key, expected] of Object.entries(samples)) {
  const pair = pairs[key];
  assert.equal(pair.source, nativeHandoffFixtures[key]);
  assert.equal(hash(sample(pair.source)), pair.sha[0]);
  assert.equal(basename(pair.file), pair.file);
  inputs.push({ key, expected, path: join(fixtures, pair.source), side: 'source', sha: pair.sha[0] },
    { key, expected, path: join(controls, pair.file), side: 'resaved', sha: pair.sha[1] });
}

test('Only known audio aliases affect static review. Links remain unavailable.', () => {
  const media = { type: 'audio', mimeType: 'audio/x-wav', resourceId: 'clip' };
  for (const mimeType of ['audio/not-real', 'audio/x-wav-unknown', 'audio/x-ms-wma']) {
    assert.equal(staticMediaReview({ ...media, mimeType }).playbackCheck, 'unsupported-container');
  }
  assert.equal(staticMediaReview({ ...media, type: 'video' }).playbackCheck, 'unsupported-container');
  for (const externalSource of [undefined, 'https://example.invalid/clip.wav']) {
    const check = staticMediaReview({ ...media, resourceId: undefined, externalSource });
    assert.equal(check.playbackCheck, 'unavailable');
    assert.equal(check.source, externalSource ? 'external' : 'missing');
  }
});

for (const { key, expected, path, side, sha } of inputs) {
  test(key + ' ' + side + ' | Agent page and shape review agree on unchanged embedded WAV', () => {
    const bytes = readFileSync(path);
    assert.equal(hash(bytes), sha);
    const doc = open(path, bytes);
    try {
      const ast = doc.ast(), state = doc.state();
      const page = doc.preview({ view: 'pptx-agent-page', selector: { page: 1, width: 320 } }).metadata.review;
      const [audio] = page.objects.filter(item => item.shapeId === '91' && item.media);
      assert.equal(audio.selector.scope, 'shape');
      assert.equal(audio.selector.slideId, '256');
      const read = selector => doc.preview({ view: 'pptx-agent-ast', selector }).pptx.shape;
      const shape = read(audio.selector);
      assert.equal(shape.type, 'audio');
      const media = shape.media;
      assert.equal(media.source, 'embedded');
      assert.equal(media.mimeType, side === 'source' ? 'audio/wav' : 'audio/x-wav');
      assert.equal(media.playback.volume, expected.volume);
      assert.equal(media.narration, key === 'P123');
      if (key === 'P123') {
        assert.equal(media.playback.autoplay, true);
        assert.equal(media.playback.startDelayMs, 330);
        assert.deepEqual(media.trim, { startMs: 620, endMs: 370 });
      }
      // Check the bytes behind the exact active AST binding, not its extension.
      const clip = doc.readPreviewResource(media.resourceId);
      const wav = Buffer.from(clip.bytes);
      assert.equal(clip.mimeType, media.mimeType);
      assert.equal(wav.length, expected.bytes);
      assert.equal(hash(wav), expected.sha);
      assert.equal(wav.toString('ascii', 0, 4), 'RIFF');
      assert.equal(wav.toString('ascii', 8, 12), 'WAVE');
      const duration = pptxMediaDuration(wav);
      assert.equal(duration, expected.duration);
      assert.equal(pptxMediaDuration(wav.subarray(0, 12)), undefined);
      const video = read({ scope: 'shape', slideId: '256', shapeId: '90', detail: true }).media;
      assert.equal(video.captions.total, side === 'source' ? 1 : 0);
      assert.equal(video.playback.muted, true);
      assert.equal(video.playback.volume, 48);
      const insert = {
        kind: 'presentation.addAudio', slideId: '256', shapeId: '12345', name: 'cue.wav',
        dataBase64: wav.toString('base64'), bounds: { x: 2000, y: 2000, width: 600000, height: 600000 }
      };
      assert.throws(() => doc.preflight({ ...insert, mimeType: 'audio/x-wav' }), /MIME type is unsupported: audio\/x-wav/);
      assert.equal(doc.preflight({ ...insert, mimeType: 'audio/wav' }).changed, true);
      assert.strictEqual(doc.ast(), ast);
      assert.deepEqual(doc.state(), state);
      assert.equal(hash(readFileSync(path)), hash(bytes));
      for (const field of ['mimeType', 'resourceId', 'sourceRelationshipId', 'playbackCheck', 'preview']) {
        assert.equal(audio.media[field], media[field], field);
      }
      assert.equal(media.preview, 'static-only');
      report.readings.push({
        key, side, package: hash(bytes), mime: media.mimeType, resourceId: media.resourceId,
        audio: hash(wav), size: wav.length, duration, playback: media.playback, trim: media.trim,
        playbackCheck: media.playbackCheck, pageCheck: audio.media.playbackCheck,
        captionCount: video.captions.total, aliasInsertionRejected: true
      });
      assert.equal(media.playbackCheck, 'not-tested');
    } finally {
      doc.close();
    }
  });
}

test('All selected files inspected', () => {
  assert.equal(report.readings.length, inputs.length);
  assert.equal(hash(readFileSync(manifest)), report.controls);
  for (const { path, sha } of inputs) assert.equal(hash(readFileSync(path)), sha);
  writeFileSync(join(output, 'wave-review.json'), JSON.stringify(report, null, 2) + '\n', { flag: 'wx' });
});
