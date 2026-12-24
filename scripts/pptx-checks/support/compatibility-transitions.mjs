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
import assert from 'node:assert/strict';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { writeCopy, editions, validateParts } from './native-edits.mjs';
import { sha256 as sha } from '../../pptx-external-agent-roundtrip.mjs';
import {
  output, sample, build, createPptxDocumentSession, validatePptxSchema, readOoxmlArchive,
  writeOoxmlArchive, readArchiveText, writeArchiveText, ns, SUPPORTED_PPTX_NAMESPACES, findOoxmlElements,
  getOoxmlAttribute, part, base, attr, slide, openSample,
  project, roundTrip,
} from './compatibility-parts.mjs';

const side = ['l', 'u', 'r', 'd'];
const corners = ['lu', 'ru', 'ld', 'rd'];
const orientations = ['horz', 'vert'];
const directions = values => values.map(direction => ({ direction }));
const transitions = {
  blinds: directions(orientations), checker: directions(orientations), comb: directions(orientations), randomBar: directions(orientations),
  cover: directions([...side, ...corners]), pull: directions([...side, ...corners]), push: directions(side), wipe: directions(side),
  strips: directions(corners), zoom: directions(['out', 'in']),
  split: orientations.flatMap(orientation => ['out', 'in'].map(direction => ({ orientation, direction }))),
  cut: [{ throughBlack: false }, { throughBlack: true }], fade: [{ throughBlack: false }, { throughBlack: true }],
  wheel: [0, 1, 2, 3, 4, 8, 0xffffffff].map(spokes => ({ spokes })),
  circle: [], dissolve: [], diamond: [], newsflash: [], plus: [], random: [], wedge: [], none: [],
};
const invalidEffects = [
  ['split', { orientation: 'bad' }], ['split', { direction: 'l' }], ['strips', { direction: 'l' }],
  ['cover', { direction: 'up' }], ['push', { direction: 'ru' }], ['zoom', { direction: 'down' }],
  ['wheel', { spokes: -1 }], ['wheel', { spokes: 0x100000000 }], ['wheel', { spokes: 1.5 }],
  ['cut', { throughBlack: 2 }], ['blinds', { direction: 'out' }], ['fade', { speed: 'instant' }],
  ['wipe', { advanceAfterMs: 0x100000000 }], ['wipe', { advanceAfterMs: -1 }], ['wipe', { advanceOnClick: 2 }],
];
const effectFields = { direction: 'dir', orientation: 'orient', spokes: 'spokes', throughBlack: 'thruBlk' };
const timingFields = { speed: 'spd', advanceAfterMs: 'advTm', advanceOnClick: 'advClick' };
const ext = '<p:extLst><p:ext uri="{F6F9114D-ABC3-4B7D-89C9-D65A0874BE25}"><k:hold xmlns:k="urn:mokrew:retain" token="original"/></p:ext></p:extLst>';

for (const [family, file, pml] of [
  ['S', 'pptx-37-strict-channel-survey.pptx', ns.strictPresentationml],
  ['T', 'pptx-61-native-blank-presentation.pptx', ns.presentationml],
]) test('TM-06 HX-07 ' + family + ' effect parameters, schema domains, sound and extensions', async () => {
  const source = file;
  const entries = readOoxmlArchive(sample(source));
  const plain = readArchiveText(entries, part);
  function withTransition(markup) {
    const parts = new Map(entries);
    writeArchiveText(parts, part, plain.replace('</p:sld>', markup + '</p:sld>'));
    return parts;
  }
  const initial = withTransition('<p:transition><p:fade/><p:sndAc><p:endSnd/></p:sndAc>' + ext + '</p:transition>');
  const session = createPptxDocumentSession(source, writeOoxmlArchive(initial));
  const profiles = editions;
  const stored = [];
  const apply = transition => session.apply({ kind: 'presentation.setSlideTransition', slideId: slide(session).id, transition });
  const expectInvalid = async markup => {
    const parts = withTransition(markup);
    for (const edition of profiles) {
      const report = await validatePptxSchema(parts, { part, edition });
      assert.equal(report.invalidParts, 1, markup + ' ' + edition);
    }
  };
  try {
    for (const [type, options] of invalidEffects) {
      const before = session.ast();
      assert.throws(() => apply({ type, ...options }), /transition/u);
      assert.strictEqual(session.ast(), before);
      const [[key, value]] = Object.entries(options);
      const bad = ' ' + (effectFields[key] ?? timingFields[key]) + '="' + value + '"';
      await expectInvalid('<p:transition' + (timingFields[key] ? bad : '') + '><p:' + type
        + (effectFields[key] ? bad : '') + '/></p:transition>');
    }
    for (const error of ['<p:fade/><p:cut/>', '<p:unknown/>', '<p:sndAc/>', '<p:sndAc><p:stSnd/></p:sndAc>',
      '<p:sndAc><p:endSnd/><p:endSnd/></p:sndAc>', '<p:sndAc><p:endSnd/></p:sndAc><p:fade/>']) {
      await expectInvalid('<p:transition>' + error + '</p:transition>');
    }
    for (const [type, variants] of Object.entries(transitions)) {
      if (type !== 'none') await expectInvalid('<p:transition><p:' + type + '><p:bad/></p:' + type + '></p:transition>');
      for (const fields of [{}, ...variants]) {
        const index = stored.length;
        const speed = ['slow', 'med', 'fast'][index % 3];
        const advanceOnClick = index % 2 === 0;
        const advanceAfterMs = index % 2 ? 0 : 0xffffffff;
        const command = { type, speed, advanceOnClick, advanceAfterMs, ...fields };
        const before = slide(session).transition;
        assert.ok(apply(command).changed);
        const after = slide(session).transition;
        assert.deepEqual(after, { ...command, stopSound: true });
        assert.ok(session.undo());
        assert.deepEqual(slide(session).transition, before);
        assert.ok(session.redo());
        const sourceXml = session.readPart(part).toString();
        assert.ok(sourceXml.includes(ext));
        const nodes = findOoxmlElements(project(session, base), pml, 'transition');
        assert.equal(nodes.length, 1);
        const element = findOoxmlElements(nodes[0], pml, type)[0];
        if (type !== 'none') for (const [field, name] of Object.entries(effectFields)) {
          const expected = fields[field];
          const raw = typeof expected === 'boolean' ? String(+expected) : expected?.toString();
          assert.equal(attr(element, name), raw, type + ' ' + name);
        }
        const other = session.ast().presentation.slides[1] ?? slide(session);
        const markup = slide(session).transitionMarkup;
        session.apply({ kind: 'presentation.setSlideHidden', slideId: other.id, hidden: !other.hidden });
        assert.deepEqual(slide(session).transitionMarkup, markup);
        const archiveMode = index % 2 ? 'incremental' : 'full';
        const label = 'effect-' + family + '-' + index;
        const path = join(output, label + '.pptx');
        const bytes = writeCopy(session,path,archiveMode);
        const cold = createPptxDocumentSession(path,bytes);
        try {
          assert.deepEqual(slide(cold).transition, after);
          assert.ok(cold.readPart(part).toString().includes(ext));
          await validateParts(cold,part);
          stored.push({ label, archiveMode, command, sha256:sha(bytes) });
        } finally { cold.close() }
      }
    }
    writeFileSync(join(output, 'effect-' + family + '.json'), JSON.stringify({ build, profiles, stored }, null, 1));
    apply({ type: 'fade', throughBlack: true });
    apply({ type: 'morph', morphOption: 'byWord', advanceAfterMs: 900 });
    await roundTrip(session, 'effect-morph-' + family, cold => {
      const old = new Set([...base].filter(uri => uri !== ns.powerpoint2015Morph));
      for (const [consumer, effect, namespace] of [[SUPPORTED_PPTX_NAMESPACES, 'morph', ns.powerpoint2015Morph], [old, 'fade', pml]]) {
        const effective = findOoxmlElements(project(cold, consumer), pml, 'transition');
        assert.equal(effective.length, 1);
        assert.equal(attr(effective[0], 'advTm'), '900');
        assert.equal(findOoxmlElements(effective[0], namespace, effect).length, 1);
      }
    });
  } finally { session.close() }
});

for (const [family, file, pml, rel] of [
  ['S', 'pptx-37-strict-channel-survey.pptx', ns.strictPresentationml, ns.strictRelationshipAttributes],
  ['T', 'pptx-61-native-blank-presentation.pptx', ns.presentationml, ns.relationshipAttributes],
]) test('PM-159/160 ' + family + ' start, loop, end and source relationship', async () => {
  const wave = sample('pptx-53-harbor-cue.wav');
  const doc = openSample(file);
  const { id: slideId } = slide(doc);
  const setSound = action => doc.apply({ kind: 'presentation.setSlideTransitionSound', slideId, action });
  const start = { kind: 'start', name: 'Signal', mimeType: 'audio/wav', dataBase64: wave.toString('base64') };
  try {
    doc.apply({ kind: 'presentation.setSlideTransition', slideId, transition: { type: 'wipe', direction: 'u' } });
    for (const loop of [false, true]) {
      setSound({ ...start, loop });
      assert.ok(doc.undo());
      assert.ok(doc.redo());
      const before = slide(doc).transition.sound;
      doc.apply({ kind: 'presentation.setSlideTransition', slideId, transition: { type: 'wipe', direction: loop ? 'l' : 'r' } });
      await roundTrip(doc, 'sound-' + family + '-' + loop, async cold => {
        const sound = slide(cold).transition.sound;
        assert.deepEqual(sound, before);
        assert.equal(sound.loop, loop);
        assert.deepEqual(cold.readPreviewResource(sound.resourceId).bytes, wave);
        const [node] = findOoxmlElements(project(cold, base), pml, 'snd');
        assert.equal(getOoxmlAttribute(node, rel, 'embed'), sound.relationshipId);
        assert.equal((await cold.validateSchema({ part, edition: 'iso-2026' })).invalidParts, 0);
      });
    }
    const parts = doc.entries();
    const original = readArchiveText(parts, part);
    for (const substitute of [
      xml => xml.replace(/<p:stSnd[^>]*>/u, '<p:stSnd loop="3">'),
      xml => xml.replace(/<p:snd [^>]*\/>/u, ''),
      xml => xml.replace(/<p:snd [^>]*\/>/u, '$&$&'),
      xml => xml.replace(/<p:snd /u, '<p:unknown '),
      xml => xml.replace(/<p:stSnd/gu, '<p:unknown').replace('</p:stSnd>', '</p:unknown>'),
    ]) {
      const invalid = substitute(original);
      assert.notEqual(invalid, original);
      writeArchiveText(parts, part, invalid);
      assert.equal((await validatePptxSchema(parts, { part })).invalidParts, 1);
    }
    setSound({ kind: 'stop' });
    await roundTrip(doc, 'sound-' + family + '-stop', cold => {
      assert.equal(slide(cold).transition.sound, undefined);
      assert.equal(slide(cold).transition.stopSound, true);
    });
    setSound(null);
    await roundTrip(doc, 'sound-' + family + '-clear', cold => {
      assert.equal(findOoxmlElements(project(cold, base), pml, 'sndAc').length, 0);
    });
  } finally { doc.close() }
});
