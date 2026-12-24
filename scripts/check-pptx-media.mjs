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
import { unzipSync } from 'fflate';

export const mediaDeck = 'pptx-55-audio-video-captions.pptx';
export const mediaFilm = 'pptx-55-replacement-local.webm';
export const mediaPoster = 'pptx-55-replacement-poster.png';
export const mediaCaption = 'pptx-55-harbor-english.vtt';
export const mediaAudio = 'pptx-53-harbor-cue.wav';
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-media');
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

test('PPTX-E521 writes only the changed native media range and cold-reopens the same AST time values', async () => {
  const session = createPptxDocumentSession(file, original);
  const before = session.ast();
  const first = slides(session)[0];
  const trim = { startMs: 420, endMs: 550 };
  const nodeId = 'pptx:shape:' + first.id + ':90';
  try {
    const receipt = session.apply({ kind: 'presentation.setMediaTrim', slideId: first.id, shapeId: '90', trim });
    assert.strictEqual(session.ast().source, before.source);
    assert.notDeepEqual(first.elements.find(element => element.id === '90').mediaTrim, trim);
    assert.deepEqual(shape(session, 0, '90').mediaTrim, trim);
    assert.deepEqual(session.ast().dirtyFields[nodeId], ['mediaTrim']);
    assert.deepEqual(receipt.changedNodeIds, [nodeId]);
    assert.ok(receipt.structuralChanges.some(change => change.nodeId === nodeId && change.property === 'mediaTrim'
      && change.after.startMs === trim.startMs && change.after.endMs === trim.endMs));
    assert.deepEqual(session.preview({ view: 'pptx-agent-ast', selector: { scope: 'shape', slideId: first.id, shapeId: '90' } })
      .pptx.shape.media.trim, trim);
    assert.deepEqual(readFileSync(file), original);
    const bytes = session.save();
    const source = unzipSync(original);
    const saved = unzipSync(bytes);
    assert.deepEqual(Object.keys(saved).sort(), Object.keys(source).sort());
    assert.deepEqual(Object.keys(saved).filter(part => Buffer.compare(saved[part], source[part]) !== 0), [first.partPath]);
    assert.match(Buffer.from(saved[first.partPath]).toString(), /<p14:trim st="420" end="550"\/>/u);
    mkdirSync(output, { recursive: true });
    const witness = join(output, 'pptx-55-trim-only-reopened.pptx');
    writeFileSync(witness, bytes);
    const cold = createPptxDocumentSession(witness, readFileSync(witness));
    try {
      assert.deepEqual(shape(cold, 0, '90').mediaTrim, trim);
      const validation = await cold.validateSchema({});
      assert.ok(validation.checkedParts > 0);
      assert.equal(validation.invalidParts, 0);
    } finally { cold.close() }
  } finally { session.close() }
});

test('PPTX-P223 PPTX-E293 PPTX-E294 PPTX-E295 PPTX-E296 PPTX-E297 PPTX-E298 PPTX-E299 PPTX-E300 PPTX-E301 PPTX-E355 round-trips native video, audio and captions', async () => {
  const session = createPptxDocumentSession(file, original);
  const initial = session.ast();
  const [first, second, third] = slides(session);
  const bounds = { x: 1_500_000, y: 2_400_000, width: 4_000_000, height: 2_250_000 };
  const before = session.entries();
  const onVideo = (kind, extra) => ({ kind: 'presentation.' + kind, slideId: first.id, shapeId: '90', ...extra });
  try {
    assert.throws(() => session.apply({ kind: 'document.batch', commands: [
      { kind: 'presentation.addVideo', slideId: second.id, shapeId: '92', ...clip, bounds },
      onVideo('addMediaCaption', { ...captions, dataBase64: Buffer.from('Invalid captions').toString('base64') }),
    ] }), /WebVTT/u);
    assert.strictEqual(session.ast(), initial);
    assert.deepEqual(session.serialize(), original);
    const batch = session.apply({ kind: 'document.batch', commands: [
      { kind: 'presentation.addVideo', slideId: second.id, shapeId: '92', ...clip, bounds },
      { kind: 'presentation.addAudio', slideId: second.id, shapeId: '93', ...wav, bounds: { ...bounds, x: 6_500_000 } },
      { kind: 'presentation.addMediaCaption', slideId: second.id, shapeId: '92', ...captions },
      onVideo('replaceVideo', clip),
      onVideo('setMediaPoster', { poster: image }),
      onVideo('setMediaTrim', { trim: { startMs: 250, endMs: 150 } }),
      onVideo('setMediaPlayback', { playback: start }),
      onVideo('addMediaCaption', captions),
    ] });
    assert.equal(batch.changed, true);
    assert.ok(batch.changedNodeIds.includes('pptx:shape:' + first.id + ':90'));
    assert.ok(batch.changedNodeIds.includes('pptx:shape:' + second.id + ':92'));
    assert.ok(batch.changedNodeIds.includes('pptx:shape:' + second.id + ':93'));
    assert.equal(shape(session, 0, '90').mediaCaptions.length, 2);
    const live = session.ast();
    assert.strictEqual(live.source, initial.source);
    assert.strictEqual(live.presentation.slides[2], third);
    assert.deepEqual(readFileSync(file), original);
    const changed = shape(session, 0, '90');
    const inserted = shape(session, 1, '92');
    const addedSound = shape(session, 1, '93');
    assert.equal(changed.playback.repeatCountIndefinite,true);
    assert.equal(inserted.playback.volume,50);
    assert.equal(addedSound.playback.volume,50);
    assert.ok(live.presentation.slides[1].timingNodeIds.length >= 3);
    assert.ok(Object.isFrozen(live.presentation.slides[1].timing));
    assert.equal(initial.presentation.slides[0].elements.find(item => item.id === '90').resourceId, 'ppt/media/inspection-original.mp4');
    assert.equal(changed.relationshipId, 'rIdFixtureVideo');
    assert.notEqual(changed.resourceId, 'ppt/media/inspection-original.mp4');
    assert.ok(!live.resourcePaths.includes('ppt/media/inspection-original.mp4'));
    assert.ok(batch.structuralChanges.some(change => change.property === 'posterResourceId' && change.after === changed.posterResourceId));
    assert.ok(batch.structuralChanges.some(change => change.property === 'mediaCaptions' && change.after.at(-1).id === changed.mediaCaptions.at(-1).id));
    assert.ok(batch.changedParts.includes(changed.resourceId));
    assert.ok(batch.changedParts.includes(changed.posterResourceId));
    assert.ok(batch.changedParts.includes(inserted.mediaCaptions[0].resourceId));
    assert.equal(session.preview().presentation.slides[1].elements.find(item => item.id === inserted.id).resourceId, inserted.resourceId);
    const agentView = session.preview({ view: 'pptx-agent-ast',
      selector: { scope: 'shape', slideId: first.id, shapeId: changed.id, snapshot: session.preview({ view: 'pptx-agent-ast' }).snapshot, offset: 1, limit: 1 } });
    assert.equal(agentView.revision, session.state().revision);
    assert.equal(agentView.pptx.shape.resourceId, changed.resourceId);
    assert.equal(agentView.pptx.shape.media.mimeType, changed.mimeType);
    assert.equal(agentView.pptx.shape.media.posterResourceId, changed.posterResourceId);
    assert.deepEqual(agentView.pptx.shape.media.trim, changed.mediaTrim);
    assert.deepEqual(agentView.pptx.shape.media.playback, changed.playback);
    assert.deepEqual(agentView.pptx.shape.media.captions, { total: 2, offset: 1, items: [changed.mediaCaptions[1]] });
    for (const [id, witness] of [
      [changed.resourceId, mediaFilm], [changed.posterResourceId, mediaPoster],
      [inserted.resourceId, mediaFilm], [inserted.mediaCaptions[0].resourceId, mediaCaption],
      [addedSound.resourceId, mediaAudio],
    ]) {
      assert.ok(Object.isFrozen(live.mediaAssets[id]));
      assert.deepEqual(session.readPreviewResource(id).bytes, read(witness));
    }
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
      assert.deepEqual(addedAudio.playback, addedSound.playback);
      assert.deepEqual(addedVideo.playback, inserted.playback);
      assert.deepEqual(video.playback, changed.playback);
      assert.deepEqual(slides(reloaded)[1].timingNodeIds,live.presentation.slides[1].timingNodeIds);
      assert.deepEqual(addedVideo.mediaCaptions, inserted.mediaCaptions);
      assert.equal(addedVideo.mediaExtensionRelationshipId, inserted.mediaExtensionRelationshipId);
      assert.deepEqual(video.mediaCaptions, changed.mediaCaptions);
      assert.deepEqual([video.resourceId, video.posterResourceId], [changed.resourceId, changed.posterResourceId]);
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
    assert.ok(session.undo());
    assert.strictEqual(session.ast(), initial);
    assert.ok(session.redo());
    assert.strictEqual(session.ast().mediaAssets, live.mediaAssets);
    assert.deepEqual(readFileSync(file), original);
  } finally { session.close() }
});

test('PPTX writes table, media and z-order edits in their original sequence across a slide copy', async () => {
  const tableDeck = 'pptx-28-native-table-valve-handover.pptx';
  const input = read(tableDeck);
  const session = createPptxDocumentSession(tableDeck, input);
  const initial = session.ast();
  const source = slides(session)[0];
  const bounds = { x: 550000, y: 650000, width: 1800000, height: 1100000 };
  const authored = source.elements.map(item => item.id);
  const apply = (kind, slideId, fields) =>
    assert.equal(session.apply({ kind: 'presentation.' + kind, slideId, ...fields }).changed, true);
  try {
    apply('addTable', source.id, { shapeId: '90', name: 'Table first', bounds, rows: 2, columns: 2 });
    apply('reorderShape', source.id, { shapeId: '90', position: 0 });
    apply('addAudio', source.id, { shapeId: '91', bounds, ...wav });
    apply('addVideo', source.id, { shapeId: '92', bounds, ...clip });
    apply('reorderShape', source.id, { shapeId: '92', relativeToShapeId: '91', placement: 'before' });
    const beforeCopy = ['90', ...authored, '92', '91'];
    assert.deepEqual(slides(session)[0].elements.map(item => item.id), beforeCopy);
    apply('duplicateSlide', source.id, { name: 'Media and table at the copy point', position: 1 });
    const copyId = slides(session)[1].id;
    apply('deleteShape', source.id, { shapeId: '91' });
    apply('addAudio', copyId, { shapeId: '93', bounds, ...wav });
    apply('moveSlide', copyId, { position: slides(session).length - 1 });
    assert.strictEqual(session.ast().source, initial.source);

    const saved = session.save();
    const reopened = createPptxDocumentSession(tableDeck, saved);
    try {
      const original = slides(reopened).find(slide => slide.id === source.id);
      const duplicate = slides(reopened).at(-1);
      assert.equal(duplicate.id, copyId);
      assert.deepEqual(original.elements.map(item => item.id), beforeCopy.filter(id => id !== '91'));
      assert.deepEqual(duplicate.elements.map(item => item.id), [...beforeCopy, '93']);
      const table = duplicate.elements[0];
      assert.deepEqual([table.type, table.rows.length, table.columns.length], ['table', 2, 2]);
      for (const [id, witness] of [['92', mediaFilm], ['91', mediaAudio], ['93', mediaAudio]]) {
        const media = duplicate.elements.find(item => item.id === id);
        assert.deepEqual(reopened.readPreviewResource(media.resourceId).bytes, read(witness));
      }
      assert.equal((await reopened.validateSchema({})).invalidParts, 0);
    } finally { reopened.close() }
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, 'pptx-28-table-media-ordered-copy-reopened.pptx'), saved);
  } finally { session.close() }
});
