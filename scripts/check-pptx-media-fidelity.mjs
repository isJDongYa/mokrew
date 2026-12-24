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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';

const [fixtureRoot, output] = process.argv.slice(2).map(path => resolve(path));
assert.ok(fixtureRoot && output, 'Pass the authoritative test1 PPTX fixture root and the evidence output directory');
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

const packageModule = path => import(pathToFileURL(join(tree, 'node_modules/@mokrew/document/dist/opc', path)));
const { readOoxmlArchive, writeOoxmlArchive, readArchiveText, writeArchiveText } = await packageModule('opc/package.js');
const { parseOoxmlPackageModel } = await packageModule('ooxml/packageModel.js');
const video = (doc, slideId) => doc.ast().presentation.slides.find(page => page.id === slideId).elements.find(item => item.id === '90');
const relationsFor = (doc, slideId) => {
  const page = doc.ast().presentation.slides.find(item => item.id === slideId);
  return parseOoxmlPackageModel(doc.entries()).relationshipSets.find(set => set.sourcePart === page.partPath).relationships;
};
const commitEdit = (handle, command) => {
  const before = handle.ast().presentation;
  assert.equal(handle.apply(command).changed, true, command.kind);
  const after = handle.ast().presentation;
  assert.ok(handle.undo());
  assert.deepEqual(handle.ast().presentation, before);
  assert.ok(handle.redo());
  assert.deepEqual(handle.ast().presentation, after);
};
async function reopenBoth(doc, name, verify) {
  mkdirSync(output, { recursive: true });
  for (const archiveMode of ['incremental', 'full']) {
    const path = join(output, name + '-' + archiveMode + '.pptx');
    writeFileSync(path, doc.serialize({ archiveMode }));
    const reopened = createPptxDocumentSession(path, readFileSync(path));
    try {
      const schema = await reopened.validateSchema({ purpose: 'source' });
      assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
      verify(reopened);
    } finally { reopened.close() }
  }
}

test('HX-03 MX-060 retain authored alternate blobs when moving, adding and deleting caption tracks', async () => {
  const doc = createPptxDocumentSession(fixture, source);
  const slideId = slide(doc).id;
  const target = { slideId, shapeId: '90' };
  const read = session => video(session, slideId).mediaCaptions;
  const initial = read(doc);
  const [zh, en] = initial;
  const remove = track => commitEdit(doc, { ...target, kind: 'presentation.deleteMediaCaption', captionId: track.id });
  const move = (track, position) => commitEdit(doc, { ...target, kind: 'presentation.moveMediaCaption', captionId: track.id, position });
  const verify = (handle, expected) => {
    assert.deepEqual(read(handle), expected);
    const agent = handle.preview({ view: 'pptx-agent-ast', selector: { scope: 'shape', ...target } });
    assert.deepEqual(agent.pptx.shape.media.captions.items, expected);
  };
  try {
    assert.equal(initial.length, 2);
    const before = doc.ast();
    assert.throws(() => doc.apply({ ...target, kind: 'presentation.deleteMediaCaption', captionId: 'absent' }), /not found/u);
    assert.throws(() => doc.apply({ ...target, kind: 'presentation.moveMediaCaption', captionId: zh.id, position: 2 }), /out of range/u);
    assert.strictEqual(doc.ast(), before);
    move(en, 0);
    verify(doc, [en, zh]);
    await reopenBoth(doc, 'tracks-moved', cold => {
      verify(cold, [en, zh]);
      assert.deepEqual(cold.readPart(captionPart), doc.readPart(captionPart));
      assert.match(decode(cold.readPart(slidePart)), /r:embed="rIdFixtureCaptions" r:link="rIdLinkedTrack"/u);
    });
    const bytes = Buffer.from('WEBVTT\n\n00:00:00.100 --> 00:00:00.700\nNouveau texte\n');
    commitEdit(doc, { ...target, kind: 'presentation.addMediaCaption', label: 'Français', language: 'fr-CA',
      dataBase64: bytes.toString('base64') });
    const fr = read(doc).at(-1);
    move(fr, 1);
    remove(zh);
    verify(doc, [en, fr]);
    await reopenBoth(doc, 'tracks-remove-zh', cold => {
      verify(cold, [en, fr]);
      assert.match(decode(cold.readPart(slidePart)), /r:embed="rIdFixtureCaptions" r:link="rIdLinkedTrack"/u);
      // The external track still references the embedded Chinese fallback.
      assert.deepEqual(cold.readPart(captionPart), doc.readPart(captionPart));
      assert.deepEqual(Buffer.from(cold.readPart(fr.resourceId)), bytes);
      assert.equal(relationsFor(cold, slideId).find(link => link.id === en.relationshipId).targetMode, 'External');
    });
    remove(en);
    await reopenBoth(doc, 'tracks-remove-en', cold => {
      verify(cold, [fr]);
      assert.ok(!cold.entries().has(captionPart));
      assert.ok(!relationsFor(cold, slideId).some(link => [en.relationshipId, zh.relationshipId].includes(link.id)));
      assert.deepEqual(Buffer.from(cold.readPart(fr.resourceId)), bytes);
    });
    remove(fr);
    await reopenBoth(doc, 'tracks-clear', cold => {
      verify(cold, []);
      assert.ok(!cold.entries().has(captionPart) && !cold.entries().has(fr.resourceId));
      assert.deepEqual(cold.readPart(videoPart), doc.readPart(videoPart));
    });
  } finally { doc.close() }
});

test('HX-01 same-name video link and embedded payload belong to the slide, released after the last copy', async () => {
  const archive = readOoxmlArchive(source);
  const external = 'https://example.invalid/inspection-original.mp4';
  writeArchiveText(archive, relations, readArchiveText(archive, relations).replace('https://example.invalid/compatibility.mp4', external));
  const doc = createPptxDocumentSession(fixture, writeOoxmlArchive(archive));
  const slideId = slide(doc).id;
  const check = (cold, id) => {
    const media = video(cold, id);
    assert.equal(media.resourceId, videoPart);
    assert.equal(media.mimeType, 'video/mp4');
    assert.equal(media.posterResourceId, 'ppt/media/inspection-original.png');
    const edges = relationsFor(cold, id);
    const legacy = edges.find(link => link.id === media.relationshipId);
    const current = edges.find(link => link.id === media.mediaExtensionRelationshipId);
    assert.deepEqual([legacy.type.split('/').at(-1), legacy.targetMode, legacy.target], ['video', 'External', external]);
    assert.deepEqual([current.type.split('/').at(-1), current.targetMode, current.resolvedTarget], ['media', 'Internal', videoPart]);
    assert.deepEqual(Buffer.from(cold.entries().get(videoPart)), Buffer.from(archive.get(videoPart)));
  };
  try {
    commitEdit(doc, { kind: 'presentation.duplicateSlide', slideId });
    const copy = doc.ast().presentation.slides.at(-1).id;
    await reopenBoth(doc, 'video-same-name', cold => { check(cold, slideId); check(cold, copy) });
    commitEdit(doc, { kind: 'presentation.deleteShape', slideId, shapeId: '90' });
    await reopenBoth(doc, 'video-shared', cold => {
      check(cold, copy);
      assert.ok(!relationsFor(cold, slideId).some(link => link.target === external || link.resolvedTarget === videoPart));
    });
    commitEdit(doc, { kind: 'presentation.deleteShape', slideId: copy, shapeId: '90' });
    await reopenBoth(doc, 'video-unreferenced', cold => {
      assert.equal(cold.entries().has(videoPart), false);
      assert.equal(cold.entries().has(captionPart), false);
      assert.equal(cold.entries().has(audioPart), true);
      assert.ok(!relationsFor(cold, copy).some(link => link.target === external || link.resolvedTarget === videoPart));
    });
  } finally { doc.close() }
});

test('HX-10 replace the primary video without changing the copied slide, timeline or linked fallback', async () => {
  const doc = createPptxDocumentSession(fixture, source);
  const slideId = slide(doc).id;
  const original = video(doc, slideId);
  const replacement = readFileSync(join(fixtureRoot, 'pptx-55-replacement-local.webm'));
  try {
    commitEdit(doc, { kind: 'presentation.duplicateSlide', slideId });
    const copy = doc.ast().presentation.slides.at(-1).id;
    commitEdit(doc, { kind: 'presentation.replaceVideo', slideId, shapeId: '90', name: 'Replacement WebM',
      mimeType: 'video/webm', dataBase64: replacement.toString('base64') });
    const updated = video(doc, slideId).resourceId;
    assert.notEqual(updated, videoPart);
    await reopenBoth(doc, 'video-replaced', cold => {
      for (const id of [slideId, copy]) {
        const shape = video(cold, id);
        const part = id === copy ? videoPart : updated;
        assert.equal(shape.resourceId, part);
        assert.deepEqual(shape.mediaCaptions, original.mediaCaptions);
        assert.deepEqual(shape.mediaBookmarks, original.mediaBookmarks);
        assert.deepEqual(shape.mediaTrim, original.mediaTrim);
        const edges = relationsFor(cold, id);
        assert.equal(edges.find(edge => edge.id === shape.relationshipId).target, 'https://example.invalid/compatibility.mp4');
        assert.equal(edges.find(edge => edge.id === shape.activeMediaRelationshipId).resolvedTarget, part);
        assert.deepEqual(Buffer.from(cold.entries().get(part)), id === copy ? Buffer.from(doc.readPart(videoPart)) : replacement);
      }
    });
  } finally { doc.close() }
});
