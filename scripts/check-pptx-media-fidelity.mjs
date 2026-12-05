import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';

const [fixtureRoot, output] = process.argv.slice(2).map(path => resolve(path));
assert.ok(fixtureRoot && output, 'Pass the authoritative test1 PPTX fixture root and the evidence output directory');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const runtime = join(tree, 'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime');
const importRuntime = path => import(pathToFileURL(join(runtime, path)).href);
const { createPptxDocumentSession } = await importRuntime('session.js');
const { compilePptxArchive } = await importRuntime('compiler/package.js');
const fixture = join(fixtureRoot, 'regressions/pptx-102-native-media-source-timing-and-tracks.pptx');
const source = readFileSync(fixture);
const slidePart = 'ppt/slides/slide1.xml';
const relations = 'ppt/slides/_rels/slide1.xml.rels';
const videoPart = 'ppt/media/inspection-original.mp4';
const audioPart = 'ppt/media/harbor-cue.wav';
const captionPart = 'ppt/media/inspection-zh.vtt';
const decode = bytes => new TextDecoder().decode(bytes);
const slide = handle => handle.ast().presentation.slides[0];

function inspect(handle, volume) {
  const [video, audio] = ['90', '91'].map(id => slide(handle).elements.find(shape => shape.id === id));
  assert.deepEqual([video.type, video.relationshipId, video.mediaExtensionRelationshipId, video.activeMediaRelationshipId, video.resourceId],
    ['video', 'rIdFixtureVideo', 'rIdFixtureVideoExt', 'rIdFixtureVideoExt', videoPart]);
  assert.equal(video.externalSource, undefined);
  assert.deepEqual([audio.type, audio.relationshipId, audio.resourceId], ['audio', 'rIdFixtureAudio', audioPart]);
  assert.equal(handle.readPreviewResource(videoPart).mimeType, 'video/mp4');
  assert.equal(handle.readPreviewResource(audioPart).mimeType, 'audio/wav');
  assert.deepEqual(video.mediaTrim, { startMs: 180, endMs: 2120 });
  assert.deepEqual(video.mediaBookmarks, [{ name: 'At gate', timeMs: 420 }, { name: 'Subtitle check', timeMs: 760 }]);
  assert.deepEqual(audio.playback, {
    volume: 50, muted: false, playAcrossSlides: 1, showWhenStopped: true, loop: false, rewind: false, narration: false,
  });
  assert.equal(video.playback.autoplay, undefined);
  assert.equal(video.playback.volume, volume);
  assert.equal(video.playback.muted, true);
  assert.equal(video.playback.loop, false);
  assert.equal(video.playback.repeatTimes, 2);
  assert.deepEqual(video.mediaCaptions.map(({ label, relationshipId, language, displayLocation, resourceId, externalSource }) =>
    [label, relationshipId, language, displayLocation, resourceId, externalSource]), [
    ['巡查字幕', 'rIdFixtureCaptions', 'zh-CN', 'media', captionPart, undefined],
    ['Linked language', 'rIdLinkedTrack', 'en-GB', 'media', undefined, 'https://example.invalid/fixture-caption.vtt'],
  ]);
  assert.equal(handle.readPreviewResource(captionPart).mimeType, 'text/vtt');
  const view = shape => handle.preview({ view: 'pptx-agent-ast', selector: { scope: 'shape', slideId: slide(handle).id, shapeId: shape.id } });
  const videoView = view(video);
  const videoAgent = videoView.pptx.shape.media;
  const audioAgent = view(audio).pptx.shape.media;
  assert.equal(videoView.revision, handle.state().revision);
  assert.deepEqual([videoAgent.sourceRelationshipId, videoAgent.legacyRelationshipId, videoAgent.extensionRelationshipId],
    ['rIdFixtureVideoExt', 'rIdFixtureVideo', 'rIdFixtureVideoExt']);
  assert.equal(audioAgent.sourceRelationshipId, 'rIdFixtureAudio');
  assert.deepEqual(videoAgent.trim, video.mediaTrim);
  assert.deepEqual(videoAgent.playback, video.playback);
  assert.deepEqual(audioAgent.playback, audio.playback);
  assert.deepEqual(videoAgent.captions.items, video.mediaCaptions);
  assert.deepEqual(videoAgent.bookmarks.items, video.mediaBookmarks);
  return { video: videoAgent, audio: audioAgent };
}

test('PPTX-P221 PPTX-P222 PPTX-P223 PPTX-P224 PPTX-P225 PPTX-P227 native and Agent media survives incremental AST compilation', async () => {
  mkdirSync(output, { recursive: true });
  const session = createPptxDocumentSession(fixture, source);
  try {
    const sourceSchema = await session.validateSchema({});
    assert.ok(sourceSchema.checkedParts > 0);
    assert.equal(sourceSchema.invalidParts, 0, JSON.stringify(sourceSchema));
    const before = inspect(session, 48);
    const initial = session.ast();
    const original = session.entries();
    const slideId = slide(session).id;
    const receipt = session.apply({
      kind: 'presentation.setMediaPlayback', slideId, shapeId: '90', playback: { volume: 27.5, muted: true, loop: false },
    });
    const nodeId = `pptx:shape:${slideId}:90`;
    assert.deepEqual(receipt.changedNodeIds, [nodeId]);
    assert.strictEqual(session.ast().source, initial.source);
    assert.deepEqual(session.ast().dirtyFields[nodeId], ['playback']);
    assert.equal(session.state().legacyFallbackCount, 0);
    const live = inspect(session, 27.5);
    assert.deepEqual(readFileSync(fixture), source);
    const compiled = compilePptxArchive(session.ast(), original);
    assert.deepEqual(compiled.changedParts, [slidePart]);
    assert.deepEqual(session.serialize(), compiled.bytes);
    const witness = join(output, 'pptx-102-compiled-volume-reopened.pptx');
    writeFileSync(witness, compiled.bytes);
    const cold = createPptxDocumentSession(witness, readFileSync(witness));
    try {
      assert.deepEqual(inspect(cold, 27.5), live);
      const coldSchema = await cold.validateSchema({});
      assert.ok(coldSchema.checkedParts > 0);
      assert.equal(coldSchema.invalidParts, 0, JSON.stringify(coldSchema));
      for (const part of [relations, videoPart, audioPart, captionPart])
        assert.deepEqual(cold.entries().get(part), original.get(part), part);
      const xml = decode(cold.entries().get(slidePart));
      assert.match(xml, /<p:cMediaNode vol="27500" mute="1"[^>]*><p:cTn id="2"[^>]*repeatCount="2000"/u);
      assert.match(xml, /<p14:trim st="0\.18s" end="2120000µs"\/>/u);
      assert.match(xml, /r:embed="rIdFixtureCaptions" r:link="rIdLinkedTrack"/u);
      assert.match(decode(cold.entries().get(relations)), /Target="https:\/\/example\.invalid\/compatibility\.mp4" TargetMode="External"/u);
      writeFileSync(join(output, 'pptx-102-ast-media-roundtrip.json'), JSON.stringify({
        before, live, cold: inspect(cold, 27.5), sourceSchema, coldSchema, changedParts: compiled.changedParts,
      }, null, 2) + '\n');
    } finally { cold.close() }
  } finally { session.close() }
});
