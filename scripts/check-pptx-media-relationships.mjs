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
import { execFileSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync, zipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-media-relationships');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
const original = join(fixtures, 'pptx-78-narration-and-saved-timings.pptx');
const replacement = readFileSync(join(fixtures, 'pptx-53-harbor-cue.wav'));
const sourcePart = 'ppt/media/harbor-cue.wav';
const slidePart = 'ppt/slides/slide1.xml';
const relationshipPart = 'ppt/slides/_rels/slide1.xml.rels';
const divergent = join(fixtures, 'regressions/pptx-106-legacy-wave-and-independent-media.pptx');
const legacyVideo = 'https://example.invalid/compatibility.mp4';
const modernVideo = 'ppt/media/inspection-original.mp4';
const webm = readFileSync(join(fixtures, 'pptx-55-replacement-local.webm'));
const decode = bytes => Buffer.from(bytes).toString('utf8');
const fixVideo = (slideId, id = '90') => ({ kind: 'presentation.replaceVideo', slideId, shapeId: id,
  name: 'Replacement WebM', mimeType: 'video/webm', dataBase64: webm.toString('base64') });
const media = (session, id, index = 0) => session.ast().presentation.slides[index].elements.find(shape => shape.id === id);

test('PPTX-E354 edit preserves a second shape using the same OPC relationship IDs and a separate alias to the original media part', async () => {
  const entries = unzipSync(readFileSync(original));
  const sourceXml = Buffer.from(entries[slidePart]).toString();
  const existing = [...sourceXml.matchAll(/<p:pic\b[^>]*>[\s\S]*?<\/p:pic>/gu)].map(result => result[0]).find(picture => /<p:cNvPr\b[^>]*\bid="91"/u.test(picture));
  assert.match(existing, /r:link="rIdFixtureAudio"/u);
  const duplicate = existing.replace(/(<p:cNvPr\b[^>]*\bid=")91"/u, '$1191"');
  assert.match(duplicate, /<p:cNvPr\b[^>]*\bid="191"/u);
  entries[slidePart] = Buffer.from(sourceXml.replace(existing, () => existing + duplicate));
  const input = createPptxDocumentSession(original, zipSync(entries));
  let saved;
  try {
    const slide = input.ast().presentation.slides[0];
    assert.ok(slide.elements.some(shape => shape.id === '191' && shape.resourceId === sourcePart));
    assert.equal((await input.validateSchema({})).invalidParts, 0);
    const edit = input.apply({ kind: 'presentation.replaceAudio', slideId: slide.id, shapeId: '91',
      name: 'local.wav', mimeType: 'audio/wav', dataBase64: replacement.toString('base64') });
    assert.equal(edit.changed, true);
    saved = input.serialize();
  } finally { input.close() }
  mkdirSync(output, { recursive: true });
  const file = join(output, 'pptx-78-replace-one-of-two-shared-media-shapes.pptx');
  writeFileSync(file, saved);
  const after = createPptxDocumentSession(file, readFileSync(file));
  try {
    const models = after.ast().presentation.slides[0].elements;
    const edited = models.find(shape => shape.id === '91');
    const retained = models.find(shape => shape.id === '191');
    assert.notEqual(edited.relationshipId, retained.relationshipId);
    assert.equal(retained.relationshipId, 'rIdFixtureAudio');
    assert.equal(retained.resourceId, sourcePart);
    assert.notEqual(edited.resourceId, sourcePart);
    assert.deepEqual(after.readPreviewResource(edited.resourceId).bytes, replacement);
    assert.deepEqual(after.readPreviewResource(retained.resourceId).bytes, Buffer.from(entries[sourcePart]));
    assert.match(after.entries().get(relationshipPart).toString(), /<Relationship Id="rIdHarborCue" [^>]*Target="\.\.\/media\/harbor-cue\.wav"/u);
    for (const [part, data] of after.entries()) if (![slidePart, relationshipPart, edited.resourceId].includes(part)) {
      assert.deepEqual(data, Buffer.from(entries[part]), part);
    }
    assert.equal((await after.validateSchema({})).invalidParts, 0);
  } finally { after.close() }
});

test('PPTX-E354 writes the selected modern source and updates WAV playback while retaining independent legacy targets', async () => {
  const contents = readFileSync(divergent);
  const input = createPptxDocumentSession(divergent, contents);
  try {
    const stock = input.ast();
    const id = stock.presentation.slides[0].id;
    const original = input.entries();
    const oldAudio = media(input, '91');
    const oldVideo = media(input, '90');
    assert.equal(oldVideo.activeMediaRelationshipId, 'rIdFixtureVideoExt');
    assert.equal(oldAudio.mediaLegacyRelationshipId, 'rIdFixtureAudio');
    assert.equal((await input.validateSchema({})).invalidParts, 0);
    const invalid = { ...fixVideo(id), dataBase64: 'YQ==' };
    assert.throws(() => input.apply({ kind: 'document.batch', commands: [
      { kind: 'presentation.setMediaPlayback', slideId: id, shapeId: '91', playback: { volume: 23 } }, invalid,
    ] }), /EBML/u);
    assert.equal(input.ast(), stock);
    input.apply({ kind: 'document.batch', commands: [
      fixVideo(id), { kind: 'presentation.setMediaPlayback', slideId: id, shapeId: '91', playback: { volume: 23 } },
    ] });
    const liveVideo = media(input, '90'), liveAudio = media(input, '91');
    assert.equal(input.ast().source, stock.source);
    assert.equal(liveVideo.mediaLegacyRelationshipId, oldVideo.relationshipId);
    assert.equal(liveVideo.activeMediaRelationshipId, oldVideo.mediaExtensionRelationshipId);
    assert.deepEqual(new Set(Object.keys(input.ast().mediaResourceChanges[id]['90'].source)),
      new Set(['legacyRelationshipId', 'extensionRelationshipId', 'resourceId']));
    assert.equal(input.ast().mediaResourceChanges[id]['90'].source.legacyRelationshipId, undefined);
    assert.deepEqual([liveVideo.mediaTrim, liveVideo.mediaCaptions, liveVideo.mediaBookmarks],
      [oldVideo.mediaTrim, oldVideo.mediaCaptions, oldVideo.mediaBookmarks]);
    assert.equal(liveAudio.playback.volume, 23);
    assert.deepEqual(input.readPreviewResource(liveVideo.resourceId).bytes, webm);
    assert.deepEqual(readFileSync(divergent), contents);
    const entries = input.entries();
    assert.match(decode(entries.get(relationshipPart)), new RegExp('Target="' + legacyVideo.replace(/\./gu, '\\.') + '" TargetMode="External"', 'u'));
    assert.equal(entries.has(modernVideo), false);
    assert.deepEqual(entries.get(sourcePart), original.get(sourcePart));
    assert.match(decode(entries.get(slidePart)), /<a:wavAudioFile r:embed="rIdFixtureAudio" name="harbor-cue\.wav"\s*\//u);
    mkdirSync(output, { recursive: true });
    const file = join(output, 'pptx-106-replacement-and-wave-playback-cold.pptx');
    writeFileSync(file, input.serialize());
    const cold = createPptxDocumentSession(file, readFileSync(file));
    try {
      assert.equal(media(cold, '90').resourceId, liveVideo.resourceId);
      assert.equal(media(cold, '90').relationshipId, liveVideo.relationshipId);
      assert.equal(media(cold, '91').playback.volume, 23);
      assert.equal((await cold.validateSchema({})).invalidParts, 0);
      const mp3 = execFileSync('ffmpeg', ['-v', 'error', '-i', 'pipe:0', '-t', '0.35', '-f', 'mp3', 'pipe:1'], { input: replacement });
      cold.apply({ kind: 'presentation.replaceAudio', slideId: id, shapeId: '91',
        name: 'Converted tone', mimeType: 'audio/mpeg', dataBase64: mp3.toString('base64') });
      assert.match(decode(cold.entries().get(slidePart)), /<a:audioFile r:link="rIdFixtureAudio"\s*\//u);
      const converted = createPptxDocumentSession(file, cold.serialize());
      try {
        assert.equal(media(converted, '91').mimeType, 'audio/mpeg');
        assert.equal(media(converted, '91').playback.volume, 23);
        assert.deepEqual(converted.readPreviewResource(media(converted, '91').resourceId).bytes, mp3);
        assert.equal((await converted.validateSchema({})).invalidParts, 0);
      } finally { converted.close() }
    } finally { cold.close() }
  } finally { input.close() }
});

test('shared modern media stays assigned to the unchanged shape and is copied with its independent legacy link', async () => {
  const entries = unzipSync(readFileSync(divergent));
  const xml = decode(entries[slidePart]);
  const video = [...xml.matchAll(/<p:pic\b[^>]*>[\s\S]*?<\/p:pic>/gu)].map(match => match[0])
    .find(picture => /<p:cNvPr id="90"/u.test(picture));
  assert.ok(video);
  entries[slidePart] = Buffer.from(xml.replace(video, video + video.replace('<p:cNvPr id="90"', '<p:cNvPr id="190"')));
  const input = createPptxDocumentSession(divergent, zipSync(entries));
  try {
    const id = input.ast().presentation.slides[0].id;
    input.apply(fixVideo(id));
    const edited = media(input, '90'), untouched = media(input, '190');
    assert.notEqual(edited.mediaExtensionRelationshipId, untouched.mediaExtensionRelationshipId);
    assert.equal(untouched.resourceId, modernVideo);
    assert.equal(edited.mediaLegacyRelationshipId, untouched.mediaLegacyRelationshipId);
    input.apply({ kind: 'presentation.duplicateSlide', slideId: id, position: 1 });
    const cold = createPptxDocumentSession(divergent, input.serialize());
    try {
      for (const page of [0, 1]) {
        assert.equal(media(cold, '90', page).resourceId, edited.resourceId);
        assert.equal(media(cold, '190', page).resourceId, modernVideo);
        assert.equal(media(cold, '90', page).mediaLegacyRelationshipId, media(cold, '190', page).mediaLegacyRelationshipId);
      }
      assert.deepEqual(cold.readPreviewResource(edited.resourceId).bytes, webm);
      assert.deepEqual(cold.readPreviewResource(modernVideo).bytes, Buffer.from(entries[modernVideo]));
      assert.equal((await cold.validateSchema({})).invalidParts, 0);
    } finally { cold.close() }
  } finally { input.close() }
});
