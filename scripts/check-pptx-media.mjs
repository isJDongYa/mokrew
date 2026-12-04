import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';

export const mediaDeck = 'pptx-55-audio-video-captions.pptx';
export const mediaFilm = 'pptx-55-replacement-local.webm';
export const mediaPoster = 'pptx-55-replacement-poster.png';
export const mediaCaption = 'pptx-55-harbor-english.vtt';
export const mediaAudio = 'pptx-53-harbor-cue.wav';
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-media');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const file = join(fixtures, mediaDeck);
const original = readFileSync(file);
const read = name => readFileSync(join(fixtures, name));
const clip = { name: mediaFilm, mimeType: 'video/webm', dataBase64: read(mediaFilm).toString('base64') };
const wav = { name: mediaAudio, mimeType: 'audio/wav', dataBase64: read(mediaAudio).toString('base64') };
const image = { name: mediaPoster, mimeType: 'image/png', dataBase64: read(mediaPoster).toString('base64') };
const captions = { label: 'Harbor English', language: 'en-US', dataBase64: read(mediaCaption).toString('base64') };
const start = { volume: 26, muted: true, loop: true, autoplay: true, startDelayMs: 220 };
const slides = source => source.ast().presentation.slides;
const shape = (session, page, id) => slides(session)[page].elements.find(element => element.id === id);

test('PPTX-P221 PPTX-P222 PPTX-P224 PPTX-P225 PPTX-P227 reads both authored local media sources and their default state', async () => {
  const session = createPptxDocumentSession(file, original);
  try {
    const video = shape(session, 0, '90');
    const audio = shape(session, 0, '91');
    assert.equal(video.type, 'video');
    assert.equal(video.relationshipId, 'rIdFixtureVideo');
    assert.equal(video.resourceId, 'ppt/media/inspection-original.mp4');
    assert.equal(video.posterResourceId, 'ppt/media/inspection-original.png');
    assert.equal(audio.type, 'audio');
    assert.equal(audio.relationshipId, 'rIdFixtureAudio');
    assert.equal(audio.resourceId, 'ppt/media/harbor-cue.wav');
    assert.equal(video.playback.autoplay, undefined);
    assert.equal(video.playback.volume, 48);
    assert.equal(video.playback.muted, true);
    assert.equal(video.playback.loop, false);
    assert.equal(audio.playback.volume, 35);
    assert.deepEqual(video.mediaCaptions.map(({ displayLocation, label, language, relationshipId, resourceId }) =>
      [displayLocation, label, language, relationshipId, resourceId]),
    [['media', '巡查字幕', 'zh-CN', 'rIdFixtureCaptions', 'ppt/media/inspection-zh.vtt']]);
    assert.equal(session.readPreviewResource(video.mediaCaptions[0].resourceId).mimeType, 'text/vtt');
    assert.equal((await session.validateSchema({})).invalidParts, 0);
  } finally { session.close() }
});

test('PPTX-P223 PPTX-E293 PPTX-E294 PPTX-E295 PPTX-E296 PPTX-E297 PPTX-E298 PPTX-E299 PPTX-E300 PPTX-E301 PPTX-E355 round-trips native video, audio and captions', async () => {
  const session = createPptxDocumentSession(file, original);
  const [first, second, third] = slides(session);
  const bounds = { x: 1_500_000, y: 2_400_000, width: 4_000_000, height: 2_250_000 };
  const before = session.entries();
  const onVideo = (kind, extra) => ({ kind: 'presentation.' + kind, slideId: first.id, shapeId: '90', ...extra });
  try {
    const batch = session.apply({ kind: 'document.batch', commands: [
      { kind: 'presentation.addVideo', slideId: second.id, shapeId: '92', ...clip, bounds },
      { kind: 'presentation.addAudio', slideId: second.id, shapeId: '93', ...wav, bounds: { ...bounds, x: 6_500_000 } },
      onVideo('replaceVideo', clip),
      onVideo('setMediaPoster', { poster: image }),
      onVideo('setMediaTrim', { trim: { startMs: 250, endMs: 150 } }),
      onVideo('setMediaPlayback', { playback: start }),
      onVideo('addMediaCaption', captions),
    ] });
    assert.equal(batch.changed, true);
    assert.equal(session.state().legacyFallbackCount, 0);
    assert.ok(batch.changedNodeIds.includes('pptx:shape:' + first.id + ':90'));
    assert.ok(batch.changedNodeIds.includes('pptx:shape:' + second.id + ':92'));
    assert.ok(batch.changedNodeIds.includes('pptx:shape:' + second.id + ':93'));
    assert.equal(shape(session, 0, '90').mediaCaptions.length, 2);
    mkdirSync(output, { recursive: true });
    const saved = join(output, 'pptx-55-media-ast-reopened.pptx');
    writeFileSync(saved, session.serialize());
    const reloaded = createPptxDocumentSession(saved, readFileSync(saved));
    try {
      const video = shape(reloaded, 0, '90');
      const addedVideo = shape(reloaded, 1, '92');
      const addedAudio = shape(reloaded, 1, '93');
      assert.equal(video.relationshipId, 'rIdFixtureVideo');
      assert.equal(video.name, 'Inspection walk-through');
      assert.equal(video.mimeType, 'video/webm');
      assert.equal(addedVideo.type, 'video');
      assert.equal(addedAudio.type, 'audio');
      assert.deepEqual(reloaded.readPreviewResource(addedVideo.resourceId).bytes, read(mediaFilm));
      assert.deepEqual(reloaded.readPreviewResource(addedAudio.resourceId).bytes, read(mediaAudio));
      assert.deepEqual(reloaded.readPreviewResource(video.resourceId).bytes, read(mediaFilm));
      assert.deepEqual(reloaded.readPreviewResource(video.posterResourceId).bytes, read(mediaPoster));
      assert.deepEqual(video.mediaTrim, { startMs: 250, endMs: 150 });
      for (const [key, value] of Object.entries(start)) assert.equal(video.playback[key], value, key);
      assert.deepEqual(video.mediaCaptions.map(caption => [caption.language, caption.label]), [['zh-CN', '巡查字幕'], ['en-US', 'Harbor English']]);
      assert.deepEqual(reloaded.readPreviewResource(video.mediaCaptions[1].resourceId).bytes, read(mediaCaption));
      const parts = reloaded.entries();
      const timing = new TextDecoder().decode(parts.get(first.partPath));
      assert.match(timing, /<p:cMediaNode vol="26000" mute="1"[^>]*><p:cTn id="2"[^>]*repeatCount="indefinite"[^>]*><p:stCondLst><p:cond delay="220"\/>/u);
      assert.match(timing, /<p14:trim st="250" end="150"\/>/u);
      assert.deepEqual(parts.get(third.partPath), before.get(third.partPath));
      assert.ok(!parts.has('ppt/media/inspection-original.mp4'), 'old unshared video data removed');
      assert.equal((await reloaded.validateSchema({})).invalidParts, 0);
    } finally { reloaded.close() }
  } finally { session.close() }
});
