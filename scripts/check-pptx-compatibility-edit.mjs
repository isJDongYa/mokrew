import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const fixtures = resolve(process.argv[2] ?? join(process.env.MOKREW_TEST1_DIR ?? '../../test_echo_code/test1', '__echoink_document_fixtures__/pptx'));
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-compatibility-edit');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = path => import(pathToFileURL(join(tree, 'node_modules/@mokrew', path)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { PPTX_EDITABLE_ANIMATIONS } = await load('growth.document.pptx/dist/engine/pptxRuntime/presentation/editorConstants.js');
const { readOoxmlArchive, writeOoxmlArchive, readArchiveText, writeArchiveText } = await load('document/dist/opc/opc/package.js');
const { OOXML_NAMESPACE: ns, SUPPORTED_PPTX_NAMESPACES } = await load('document/dist/opc/ooxml/namespaces.js');
const { parseOoxmlXml, findOoxmlElements, getOoxmlAttribute } = await load('document/dist/opc/ooxml/xmlAst.js');
const { parseOoxmlPackageModel } = await load('document/dist/opc/ooxml/packageModel.js');
const { processMarkupCompatibility } = await load('document/dist/opc/ooxml/mce.js');

const part = 'ppt/slides/slide1.xml';
const base = new Set([...SUPPORTED_PPTX_NAMESPACES].filter(uri => uri !== ns.powerpoint2010));
const attr = (node, key) => getOoxmlAttribute(node, '', key);
const slide = session => session.ast().presentation.slides[0];
const open = path => createPptxDocumentSession(path, readFileSync(path));
const checked = async session => {
  const report = await session.validateSchema({ part });
  assert.equal(report.checkedParts, 1);
  assert.equal(report.invalidParts, 0, JSON.stringify(report.issues));
};
const project = (session, supported) => processMarkupCompatibility(
  parseOoxmlXml(session.readPart(part).toString(), part), supported, { validateOrder: true, ignorePreservation: true });

mkdirSync(output, { recursive: true });
async function roundTrip(session, label, verify) {
  for (const archiveMode of ['incremental', 'full']) {
    const path = join(output, label + '-' + archiveMode + '.pptx');
    writeFileSync(path, session.serialize({ archiveMode }));
    const cold = open(path);
    try {
      await checked(cold);
      await verify(cold);
    } finally { cold.close() }
  }
  assert.equal(session.state().legacyFallbackCount, 0);
}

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
    const entries = readOoxmlArchive(readFileSync(join(fixtures, file)));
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
  const source = join(fixtures, 'pptx-55-audio-video-captions.pptx');
  const session = open(source);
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
});

test('guideAppearance edits registered guide settings after reopening and retains unrelated metadata', async () => {
  const path = join(fixtures, 'regressions/xsd-vendor-transitions/ms-pptx-guide-attributes.pptx');
  const presentation = 'ppt/presentation.xml';
  const change = (session, patch) => {
    const view = session.ast().presentation.viewProperties;
    const guides = view.guides.map(guide => guide.id === 101 ? { ...guide, ...patch } : guide);
    session.apply({ ...view, guides, kind: 'presentation.setViewProperties' });
  };
  const session = open(path);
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
  const source = join(fixtures, file);
  const entries = readOoxmlArchive(readFileSync(source));
  const plain = readArchiveText(entries, part);
  function withTransition(markup) {
    const parts = new Map(entries);
    writeArchiveText(parts, part, plain.replace('</p:sld>', markup + '</p:sld>'));
    return parts;
  }
  const initial = withTransition('<p:transition><p:fade/><p:sndAc><p:endSnd/></p:sndAc>' + ext + '</p:transition>');
  const session = createPptxDocumentSession(source, writeOoxmlArchive(initial));
  const { validatePptxSchema } = await load('growth.document.pptx/dist/engine/pptxRuntime/presentation/packageInspection.js');
  const profiles = process.env.MOKREW_OOXML_2026_SCHEMA_DIR ? ['ecma-2016', 'iso-2026'] : ['ecma-2016'];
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
        writeFileSync(path, session.serialize({ archiveMode }));
        const cold = open(path);
        try {
          assert.deepEqual(slide(cold).transition, after);
          assert.ok(cold.readPart(part).toString().includes(ext));
          for (const edition of profiles) {
            const report = await cold.validateSchema({ part, edition });
            assert.equal(report.invalidParts, 0, JSON.stringify(report.issues));
            assert.equal(report.checkedParts, 1);
          }
          stored.push({ label, archiveMode, command });
        } finally { cold.close() }
      }
    }
    writeFileSync(join(output, 'effect-' + family + '.json'), JSON.stringify({ profiles, stored }, null, 1));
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

test('HX-05/06/16 MX-063/064/065 distinct identities and slide-local modern threads coexist with legacy comments', async () => {
  const source = join(fixtures, 'pptx-52-native-review-anchors.pptx');
  const doc = open(source);
  const deck = session => session.ast().presentation;
  const author = n => ({ authorName: 'Alex Song', authorInitials: 'AS', authorProviderId: 'local-fixture',
    authorUserId: 'local-alex-' + n, createdAt: '2026-03-18T10:30:00.000Z' });
  const legacy = doc.readPart('ppt/comments/legacy-checks.xml');
  const originalAuthors = doc.readPart('ppt/review-roster.xml');
  const check = (session, list) => {
    const model = parseOoxmlPackageModel(session.entries());
    const parts = new Set();
    for (const entry of list) {
      const current = deck(session).slides.find(s => s.id === entry.slideId);
      const thread = current.modernComments.find(c => c.id === entry.id);
      assert.equal(thread.authorId, entry.authorId);
      assert.equal(thread.authorUserId, entry.authorUserId);
      assert.deepEqual(thread.anchor, entry.anchor);
      assert.equal(thread.replies[0].status, 'resolved');
      assert.equal(thread.replies[0].text, 'reply ' + entry.slideId);
      assert.equal(thread.replies[0].reactions[0].type, 'like');
      const relations = model.relationshipSets.find(r => r.sourcePart === current.partPath).relationships;
      const relation = relations.find(r => r.resolvedTarget === thread.partPath);
      assert.ok(relation);
      assert.ok(!parts.has(relation.resolvedTarget));
      parts.add(relation.resolvedTarget);
      const xml = session.readPart(relation.resolvedTarget).toString();
      assert.ok(xml.includes(thread.id));
      assert.ok(xml.includes(thread.replies[0].id));
      assert.ok(!list.some(other => other.id !== entry.id && xml.includes(other.id)));
    }
    assert.deepEqual(session.readPart('ppt/comments/legacy-checks.xml'), legacy);
    assert.deepEqual(session.readPart('ppt/review-roster.xml'), originalAuthors);
  };
  const list = [];
  try {
    for (const [index, slide] of deck(doc).slides.entries()) {
      const slideId = slide.id;
      const who = author(index);
      doc.apply({ kind: 'presentation.addModernComment', slideId, text: 'root ' + slideId,
        anchor: { kind: 'text', shapeId: '2', start: 0, length: 5 }, ...who });
      const latest = () => deck(doc).slides[index].modernComments.at(-1);
      const context = { slideId, commentId: latest().id };
      doc.apply({ kind: 'presentation.replyModernComment', ...context, text: 'reply ' + slideId, ...who });
      const replyId = latest().replies[0].id;
      doc.apply({ kind: 'presentation.updateModernComment', ...context, replyId, status: 'resolved' });
      doc.apply({ kind: 'presentation.addModernCommentReaction', ...context, replyId, reactionType: 'like', ...who });
      assert.ok(doc.undo());
      assert.deepEqual(latest().replies[0].reactions, []);
      assert.ok(doc.redo());
      list.push({ ...latest(), slideId });
    }
    assert.equal(list.length, 2);
    assert.notEqual(list[0].authorId, list[1].authorId);
    assert.equal(list[0].authorName, list[1].authorName);
    await roundTrip(doc, 'authors-distinct', cold => check(cold, list));
    doc.apply({ kind: 'presentation.deleteModernComment', slideId: list[0].slideId, commentId: list[0].id });
    assert.ok(doc.undo());
    assert.ok(doc.redo());
    await roundTrip(doc, 'authors-delete-one', cold => {
      check(cold, list.slice(1));
      assert.ok(!deck(cold).modernCommentAuthors.some(a => a.id === list[0].authorId));
      assert.ok(deck(cold).modernCommentAuthors.some(a => a.id === list[1].authorId));
    });
  } finally { doc.close() }
});

for (const [family, file, pml, rel] of [
  ['S', 'pptx-37-strict-channel-survey.pptx', ns.strictPresentationml, ns.strictRelationshipAttributes],
  ['T', 'pptx-61-native-blank-presentation.pptx', ns.presentationml, ns.relationshipAttributes],
]) test('PM-159/160 ' + family + ' start, loop, end and source relationship', async () => {
  const wave = readFileSync(join(fixtures, 'pptx-53-harbor-cue.wav'));
  const doc = open(join(fixtures, file));
  const { id: slideId } = slide(doc);
  const setSound = action => doc.apply({ kind: 'presentation.setSlideTransitionSound', slideId, action });
  const start = { kind: 'start', name: 'Signal', mimeType: 'audio/wav', dataBase64: wave.toString('base64') };
  const { validatePptxSchema } = await load('growth.document.pptx/dist/engine/pptxRuntime/presentation/packageInspection.js');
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
        if (process.env.MOKREW_OOXML_2026_SCHEMA_DIR) assert.equal((await cold.validateSchema({ part, edition: 'iso-2026' })).invalidParts, 0);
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

test('HX-11 MX-025 section members remain ordered by persistent slide ID after moving, deleting and duplicating', async () => {
  const doc = open(join(fixtures, 'pptx-14-sections-outline-and-notes.pptx'));
  const deck = session => session.ast().presentation;
  const validate = session => {
    const { sections, slides } = deck(session);
    const ids = slides.map(slide => slide.id);
    assert.deepEqual(sections.flatMap(section => section.slideIds), ids);
    assert.equal(new Set(ids).size, ids.length);
    const path = 'ppt/presentation.xml';
    const root = parseOoxmlXml(session.readPart(path).toString(), path);
    const nodes = findOoxmlElements(root, ns.powerpoint2010, 'section');
    assert.deepEqual(nodes.map(node => [attr(node, 'id'), findOoxmlElements(node, ns.powerpoint2010, 'sldId').map(item => attr(item, 'id'))]),
      sections.map(section => [section.id, section.slideIds]));
    return ids;
  };
  try {
    const [first, second] = deck(doc).sections;
    assert.deepEqual([first.slideIds, second.slideIds], [['256', '257', '258'], ['259', '260']]);
    for (const action of [
      { kind: 'presentation.moveSlide', slideId: '257', position: 3, sectionId: second.id },
      { kind: 'presentation.deleteSlide', slideId: '259' },
      { kind: 'presentation.duplicateSlide', slideId: '260', name: 'Section witness' },
    ]) {
      const before = validate(doc);
      assert.ok(doc.apply(action).changed);
      const after = validate(doc);
      assert.ok(doc.undo());
      assert.deepEqual(validate(doc), before);
      assert.ok(doc.redo());
      assert.deepEqual(validate(doc), after);
      assert.equal(deck(doc).sections[1].id, second.id);
      assert.ok(deck(doc).sections[1].slideIds.includes('257'));
    }
    const expected = validate(doc);
    assert.equal(expected.includes('259'), false);
    assert.equal(expected.length, 5);
    await roundTrip(doc, 'section-members', cold => {
      assert.deepEqual(validate(cold), expected);
      assert.deepEqual(deck(cold).sections, deck(doc).sections);
    });
  } finally { doc.close() }
});

const metadataFixture = name => join(fixtures, 'regressions/xsd-comment-extensions', 'pptx-' + name + '.pptx');

test('HX-02 MX-048 revisions stay attached to their original client, missing revision history blocks saving only', async () => {
  const path = metadataFixture('vendor-design-revision-owners');
  const revisionPart = 'ppt/revisions/designer-clients.xml';
  const source = readOoxmlArchive(readFileSync(path));
  const session = open(path);
  try {
    const info = session.ast().presentation.revisionInfo;
    assert.deepEqual(info, { clients: [{ id: 'test1-designer-workstation', revision: 41, wetRevision: 44, createdAt: '2026-03-18T08:00:00Z' }],
      partPath: revisionPart, hasExtensions: false });
    assert.ok(session.apply({ kind: 'presentation.setSlideHidden', slideId: slide(session).id, hidden: true }).changed);
    assert.ok(session.undo());
    assert.ok(session.redo());
    await roundTrip(session, 'revision-source', cold => {
      assert.deepEqual(cold.ast().presentation.revisionInfo, info);
      assert.equal(slide(cold).hidden, true);
      assert.deepEqual(Buffer.from(cold.readPart(revisionPart)), Buffer.from(source.get(revisionPart)));
    });
  } finally { session.close() }
  const badVersion = new Map(source);
  writeArchiveText(badVersion, revisionPart, readArchiveText(source, revisionPart).replace('v="41"', 'v="4294967296"'));
  assert.throws(() => createPptxDocumentSession(path, writeOoxmlArchive(badVersion)), /client revision/u);
  source.delete(revisionPart);
  const missing = createPptxDocumentSession(path, writeOoxmlArchive(source));
  try {
    assert.equal(missing.ast().presentation.revisionInfo, undefined);
    assert.equal(missing.ast().presentation.slides.length, 2);
    assert.ok(slide(missing).elements.length);
    const report = await missing.validateSchema({ purpose: 'source' });
    assert.deepEqual(report.issues.map(i => [i.sourcePart, i.code, i.origin]), [
      ['ppt/presentation.xml', 'missing-target', 'inherited'],
    ]);
    missing.apply({ kind: 'presentation.setSlideHidden', slideId: slide(missing).id, hidden: true });
    for (const archiveMode of ['incremental', 'full']) assert.throws(() => missing.serialize({ archiveMode }), /designer-clients/u);
  } finally { missing.close() }
});

for (const family of ['S', 'T']) test('HX-04 MX-004 copy assigns one slide creation ID without rebinding historical changes ' + family, async () => {
  const path = family === 'T' ? metadataFixture('comment-change-moniker-owners') : join(fixtures, 'pptx-37-strict-channel-survey.pptx');
  const source = readOoxmlArchive(readFileSync(path));
  const commentPart = 'ppt/comments/thread1.xml';
  const changesPart = 'ppt/changesInfo/comment-owner-changes.xml';
  if (family === 'T') {
    const withAnchor = readArchiveText(source, commentPart).replace('<p188:unknownAnchor/>',
      '<pc:sldMkLst><pc:docMk/><pc:sldMk sldId="256" cId="2104248528"/></pc:sldMkLst>');
    writeArchiveText(source, commentPart, withAnchor);
  }
  const session = createPptxDocumentSession(path, writeOoxmlArchive(source));
  const slides = doc => doc.ast().presentation.slides;
  const identities = doc => Object.fromEntries(slides(doc).map(({ id, creationId }) => [id, creationId]));
  try {
    const history = session.ast().presentation.changesInfo;
    const base = identities(session);
    const sourceId = slide(session).id;
    assert.equal(base[sourceId], 2104248528);
    assert.ok(session.apply({ kind: 'presentation.duplicateSlide', slideId: sourceId }).changed);
    const copyId = slides(session).at(-1).id;
    const expected = identities(session);
    assert.equal(new Set(Object.values(expected)).size, 3);
    assert.ok(Number.isInteger(expected[copyId]) && expected[copyId] >= 0 && expected[copyId] <= 0xffff_ffff);
    assert.ok(session.undo());
    assert.deepEqual(identities(session), base);
    assert.ok(session.redo());
    assert.deepEqual(identities(session), expected);
    const verify = doc => {
      assert.deepEqual(identities(doc), expected);
      if (!history) return;
      assert.deepEqual(doc.ast().presentation.changesInfo, history);
      const change = history.changeLists[0].documentChanges[0].slideChanges[0];
      assert.equal(change.target.slideId, sourceId);
      assert.equal(change.target.creationId, base[sourceId]);
      for (const id of [sourceId, copyId]) {
        const page = slides(doc).find(item => item.id === id);
        const [thread] = page.modernComments;
        assert.equal(thread.anchor.slideId, id);
        assert.equal(thread.anchor.slideCreationId, expected[id]);
        assert.equal(thread.id === change.modernComments[0].target.commentId, id === sourceId);
        assert.equal(thread.replies[0].id === change.modernComments[0].replies[0].target.replyId, id === sourceId);
      }
    };
    verify(session);
    assert.ok(session.apply({ kind: 'presentation.moveSlide', slideId: copyId, position: 0 }).changed);
    assert.ok(session.undo());
    assert.ok(session.redo());
    assert.equal(slide(session).id, copyId);
    verify(session);
    await roundTrip(session, 'revision-copy-' + family, cold => {
      assert.equal(slide(cold).id, copyId);
      verify(cold);
      if (history) assert.deepEqual(Buffer.from(cold.readPart(changesPart)), Buffer.from(source.get(changesPart)));
      assert.equal(cold.ast().presentation.revisionInfo, undefined);
    });
  } finally { session.close() }
});
