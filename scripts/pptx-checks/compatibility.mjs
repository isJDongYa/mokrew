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
import './support/compatibility-transitions.mjs';
import './support/compatibility-revisions.mjs';
import { checkGenerations } from './support/save-generations.mjs';
import {
  output, sample, createPptxDocumentSession, PPTX_EDITABLE_ANIMATIONS, readOoxmlArchive, writeOoxmlArchive,
  readArchiveText, writeArchiveText, ns, SUPPORTED_PPTX_NAMESPACES, parseOoxmlXml, findOoxmlElements,
  getOoxmlAttribute, part, base, attr, slide, openSample,
  open, checked, project, roundTrip,
} from './support/compatibility-parts.mjs';

function checkTransition(session, effect, delay) {
  const { transition, id: slideId } = slide(session);
  assert.equal(transition.type, effect);
  assert.equal(transition.advanceAfterMs, delay);
  assert.deepEqual(session.preview().presentation.slides[0].transition, transition);
  const inspector = session.preview({ view: 'presentation-timing-structure', slideId });
  const agent = session.preview({ view: 'pptx-agent-ast', selector: { scope: 'timing', slideId, detail: true } });
  const rows = agent.pptx.nodes.items;
  assert.deepEqual(rows, inspector.rows);
  const field = (element, key) => rows.find(n => n.name.localName === element)?.attributes.find(a => a.name.localName === key)?.value;
  assert.equal(field('transition', 'advTm'), String(delay));
  assert.ok(rows.some(node => node.name.localName === effect));
  if (effect === 'wipe') {
    assert.equal(transition.direction, 'd');
    assert.equal(field('wipe', 'dir'), 'd');
  } else {
    assert.equal(transition.advanceOnClick, false);
    assert.equal(transition.speed, 'slow');
  }
}

for (const [family, file, pml] of [
  ['S', 'pptx-37-strict-channel-survey.pptx', ns.strictPresentationml],
  ['T', 'pptx-01-operations-briefing.pptx', ns.presentationml],
]) {
  for (const variant of ['direct', 'wrap', 'nested']) test('MC-05/06/08 ' + family + ' ' + variant, async () => {
    const entries = readOoxmlArchive(sample(file));
    const source = readArchiveText(entries, part);
    const outer = 'xmlns:ux="urn:mokrew:audit:future" xmlns:mc="' + ns.markupCompatibility
      + '" mc:Ignorable="ux" mc:ProcessContent="ux:flag"';
    const transition = '<p:transition advTm="1700"><p:wipe dir="d"/></p:transition>';
    const unused = '<mc:Fallback><p:transition advTm="7700"><p:cut/></p:transition></mc:Fallback>';
    const unselected = '<mc:Choice Requires="ux"><ux:unused xmlns:r="'
      + (family === 'S' ? ns.strictRelationshipAttributes : ns.relationshipAttributes) + '" r:id="retained-unused-link" /></mc:Choice>';
    const nested = '<mc:AlternateContent>' + unselected + '<mc:Choice Requires="p"><ux:flag>'
      + '<mc:AlternateContent xmlns:ux="urn:mokrew:audit:rebound" mc:Ignorable="ux" mc:ProcessContent="ux:inside">'
      + '<mc:Choice Requires="p"><ux:inside>' + transition.replace('advTm=', 'ux:probe="keep" advTm=')
      + '</ux:inside></mc:Choice>' + unused + '</mc:AlternateContent></ux:flag></mc:Choice>' + unused + '</mc:AlternateContent>';
    const carrier = variant === 'direct' ? transition : variant === 'wrap' ? '<ux:flag>' + transition + '</ux:flag>' : nested;
    writeArchiveText(entries, part, source.replace('<p:sld ', '<p:sld ' + outer + ' ').replace('</p:cSld>', '</p:cSld>' + carrier));
    const label = variant + '-' + family;
    const path = join(output, label + '-original.pptx');
    writeFileSync(path, writeOoxmlArchive(entries));
    const session = open(path);
    try {
      await checked(session);
      checkTransition(session, 'wipe', 1700);
      session.apply({ kind: 'presentation.setSlideTransition', slideId: slide(session).id,
        transition: { type: 'fade', speed: 'slow', advanceOnClick: false, advanceAfterMs: 3200 } });
      checkTransition(session, 'fade', 3200);
      assert.ok(session.undo());
      checkTransition(session, 'wipe', 1700);
      assert.ok(session.redo());
      checkTransition(session, 'fade', 3200);
      await roundTrip(session, label, cold => {
        checkTransition(cold, 'fade', 3200);
        const xml = cold.readPart(part).toString();
        if (variant !== 'direct') assert.ok(xml.includes('<ux:flag>'));
        if (variant === 'nested') {
          assert.ok(xml.includes(unselected));
          assert.ok(xml.includes('ux:probe="keep"'));
          assert.equal(xml.split(unused).length - 1, 2);
        }
        for (const profile of [SUPPORTED_PPTX_NAMESPACES, base]) {
          const nodes = findOoxmlElements(project(cold, profile), pml, 'transition');
          assert.equal(nodes.length, 1);
          assert.equal(attr(nodes[0], 'advTm'), '3200');
          assert.equal(findOoxmlElements(nodes[0], pml, 'fade').length, 1);
          assert.equal(getOoxmlAttribute(nodes[0], 'urn:mokrew:audit:rebound', 'probe'), undefined);
        }
      });
    } finally { session.close() }
    if (variant !== 'direct') await checkGenerations(label+'-original',{pml,nested:variant==='nested'});
  });
}

function checkBookmark(session, preset, delay) {
  const effect = slide(session).animations.at(-1);
  assert.deepEqual([effect.preset, effect.trigger, effect.targetShapeId, effect.delayMs], [preset, 'mediaBookmark', '2', delay]);
  assert.deepEqual(effect.mediaBookmarkTrigger, { mediaShapeId: '90', bookmarkName: 'Start' });
  assert.deepEqual(session.preview().presentation.slides[0].animations, slide(session).animations);
  const xml = parseOoxmlXml(session.readPart(part).toString(), part);
  const p = ns.presentationml;
  const carriers = xml.children.find(n => n.kind === 'element').children.filter(n => n.name?.localName === 'AlternateContent'
    && findOoxmlElements(n, p, 'timing').length);
  assert.equal(carriers.length, 1);
  assert.deepEqual(carriers[0].children.filter(n => n.kind === 'element').map(n => n.name.localName), ['Choice', 'Fallback']);
  const active = project(session, SUPPORTED_PPTX_NAMESPACES);
  const fallback = project(session, base);
  const ids = projection => findOoxmlElements(projection, p, 'cTn').map(n => attr(n, 'id'));
  assert.deepEqual(ids(active), ids(fallback));
  for (const projection of [active, fallback]) {
    assert.equal(findOoxmlElements(projection, p, 'timing').length, 1);
    const node = findOoxmlElements(projection, p, 'cTn').find(n => attr(n, 'id') === effect.id);
    const [condition] = findOoxmlElements(node, p, 'cond');
    assert.equal(attr(condition, 'delay'), String(delay));
    const [behavior] = findOoxmlElements(node, p, 'cBhvr');
    assert.equal(attr(findOoxmlElements(behavior, p, 'spTgt')[0], 'spid'), '2');
    if (projection === active) {
      const [bookmark] = findOoxmlElements(condition, ns.powerpoint2010, 'bmkTgt');
      assert.deepEqual([attr(bookmark, 'spid'), attr(bookmark, 'bmkName')], ['90', 'Start']);
    } else {
      assert.equal(findOoxmlElements(projection, ns.powerpoint2010, 'bmkTgt').length, 0);
      assert.equal(attr(condition, 'evt'), 'onClick');
      assert.equal(attr(findOoxmlElements(condition, p, 'spTgt')[0], 'spid'), '90');
    }
  }
}

for (const preset of Object.keys(PPTX_EDITABLE_ANIMATIONS)) test('TM-07 MX-001 ' + preset, async () => {
  const source = 'pptx-55-audio-video-captions.pptx';
  const session = openSample(source);
  const slideId = slide(session).id;
  try {
    await checked(session);
    session.apply({ kind: 'presentation.setMediaBookmarks', slideId, shapeId: '90', bookmarks: [{ name: 'Start', timeMs: 800 }] });
    await checked(session);
    if(preset==='count-up')session.apply({kind:'presentation.setShapeText',slideId,shapeId:'2',paragraphs:[{runs:[{text:'78%'}]}]});
    const before = slide(session).animations;
    session.apply({ kind: 'presentation.addAnimation', slideId, shapeId: '2', preset, delayMs: 120,
      trigger: 'mediaBookmark', mediaShapeId: '90', bookmarkName: 'Start' });
    checkBookmark(session, preset, 120);
    assert.ok(session.undo());
    assert.deepEqual(slide(session).animations, before);
    assert.ok(session.redo());
    checkBookmark(session, preset, 120);
    await roundTrip(session, 'bookmark-' + preset, async cold => {
      checkBookmark(cold, preset, 120);
      const animationId = slide(cold).animations.at(-1).id;
      cold.apply({ kind: 'presentation.updateAnimation', slideId, animationId, delayMs: 240 });
      checkBookmark(cold, preset, 240);
      await checked(cold);
      cold.apply({ kind: 'presentation.removeAnimation', slideId, animationId });
      assert.deepEqual(slide(cold).animations, before);
      assert.equal(findOoxmlElements(project(cold, base), ns.presentationml, 'cTn').some(n => attr(n, 'id') === animationId), false);
      await checked(cold);
    });
  } finally { session.close() }
  await checkGenerations('bookmark-'+preset+'-full',{preset,pml:ns.presentationml});
});

test('guideAppearance edits registered guide settings after reopening and retains unrelated metadata', async () => {
  const path = 'regressions/xsd-vendor-transitions/ms-pptx-guide-attributes.pptx';
  const presentation = 'ppt/presentation.xml';
  const change = (session, patch) => {
    const view = session.ast().presentation.viewProperties;
    const guides = view.guides.map(guide => guide.id === 101 ? { ...guide, ...patch } : guide);
    session.apply({ ...view, guides, kind: 'presentation.setViewProperties' });
  };
  const session = openSample(path);
  try {
    const original = session.ast().presentation.viewProperties.guides.find(g => g.id === 101);
    assert.deepEqual(session.ast().presentation.viewProperties.guides.map(g => [g.id, g.orientation, g.position]), [
      [101, 'vertical', 1080 * 12700 / 8], [102, 'horizontal', 1510 * 12700 / 8],
    ]);
    const notes = doc => doc.readPart(presentation).toString().match(/<p15:notesGuideLst[^>]*>.*?<\/p15:notesGuideLst>/su)?.[0];
    const sourceNotes = notes(session);
    assert.match(sourceNotes, /orient="horz" pos="640"/u);
    change(session, { locked: true });
    const input = readOoxmlArchive(session.serialize());
    const locked = readArchiveText(input, presentation);
    assert.ok(locked.includes('<mkGuide:settings '));
    for (const foreign of ['', ' xmlns:f="urn:mokrew:test:future" f:flag="retain"']) {
      writeArchiveText(input, presentation, locked.replace('<mkGuide:settings ', '<mkGuide:settings' + foreign + ' '));
      const editor = createPptxDocumentSession(path, writeOoxmlArchive(input));
      try {
        const position = original.position + 12700;
        assert.throws(() => change(editor, { position }), /Unlock the PPTX guide/u);
        change(editor, { locked: false });
        change(editor, { position });
        await roundTrip(editor, 'guide-' + (foreign ? 'future' : 'native'), reopened => {
          const guide = reopened.ast().presentation.viewProperties.guides.find(g => g.id === 101);
          assert.equal(guide.locked, undefined);
          assert.equal(guide.position, position);
          assert.equal(guide.orientation, 'vertical');
          assert.equal(notes(reopened), sourceNotes);
          assert.equal(reopened.ast().presentation.viewProperties.guides[1].position, 1510 * 12700 / 8);
          const xml = reopened.readPart(presentation).toString();
          if (foreign) assert.ok(xml.includes('f:flag="retain"'));
        });
      } finally { editor.close() }
    }
  } finally { session.close() }
});
