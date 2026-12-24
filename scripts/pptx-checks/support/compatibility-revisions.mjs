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
import { test } from 'node:test';
import {
  sample, createPptxDocumentSession, readOoxmlArchive, writeOoxmlArchive, readArchiveText, writeArchiveText,
  ns, parseOoxmlXml, findOoxmlElements, parseOoxmlPackageModel, base, attr,
  slide, openSample, roundTrip,
} from './compatibility-parts.mjs';

test('HX-05/06/16 MX-063/064/065 distinct identities and slide-local modern threads coexist with legacy comments', async () => {
  const source = 'pptx-52-native-review-anchors.pptx';
  const doc = openSample(source);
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

test('HX-11 MX-025 section members remain ordered by persistent slide ID after moving, deleting and duplicating', async () => {
  const doc = openSample('pptx-14-sections-outline-and-notes.pptx');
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
      { kind: 'presentation.duplicateSlide', slideId: '256' },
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
    assert.equal(expected.length, 6);
    await roundTrip(doc, 'section-members', cold => {
      assert.deepEqual(validate(cold), expected);
      assert.deepEqual(deck(cold).sections, deck(doc).sections);
    });
  } finally { doc.close() }
});

test('MX-025 section placement rejects split ranges without changing history or filling existing gaps', () => {
  const doc = openSample('pptx-14-sections-outline-and-notes.pptx');
  const deck = () => doc.ast().presentation;
  const reject = command => {
    const before = doc.ast(), state = doc.state();
    for (const method of ['preflight', 'apply']) {
      assert.throws(() => doc[method](command), /section/);
      assert.equal(doc.ast(), before);
      assert.deepEqual(doc.state(), state);
    }
  };
  try {
    const [first, second] = deck().sections;
    for (const command of [
      { kind: 'presentation.addSlide' },
      { kind: 'presentation.duplicateSlide', slideId: '256' },
      { kind: 'presentation.moveSlide', slideId: '260' },
      { kind: 'presentation.moveSlides', slideIds: ['260'] },
    ]) {
      reject({ ...command, sectionId: second.id, position: 0 });
      reject({ ...command, sectionId: null, position: 1 });
      reject({ ...command, sectionId: second.id, position: 1 });
      reject({ ...command, sectionId: first.id, position: command.kind === 'presentation.moveSlide' ? 4 : 5 });
    }
    const insert = { kind: 'presentation.duplicateSlide', slideId: '260', position: 3, sectionId: null };
    assert.ok(doc.apply(insert).changed);
    assert.deepEqual(deck().sections, [first, second]);
    assert.ok(doc.undo());
    assert.ok(doc.apply({ kind: 'presentation.addSection', startSlideId: '259', name: 'Tail' }).changed);
    assert.deepEqual(deck().sections[1].slideIds, []);
    reject({ ...insert, position: 0, sectionId: second.id });
    assert.ok(doc.apply({ ...insert, sectionId: second.id }).changed);
    assert.deepEqual(deck().sections[1].slideIds, [deck().slides[3].id]);
    assert.ok(doc.undo());
    assert.deepEqual(deck().sections[1].slideIds, []);
    assert.ok(doc.redo());
    assert.deepEqual(deck().sections.flatMap(s => s.slideIds), deck().slides.map(s => s.id));
  } finally { doc.close() }
});

test('MX-025 a copy in another section leaves imported members in their original order', () => {
  const name = 'pptx-14-sections-outline-and-notes.pptx', part = 'ppt/presentation.xml';
  const entries = readOoxmlArchive(sample(name));
  const members = ['257', '256', '261', '258'];
  const list = members.map(id => '<p14:sldId id="' + id + '"/>').join('');
  writeArchiveText(entries, part, readArchiveText(entries, part)
    .replace(/<p14:sldIdLst>.*?<\/p14:sldIdLst>/u, '<p14:sldIdLst>' + list + '</p14:sldIdLst>'));
  const doc = createPptxDocumentSession(name, writeOoxmlArchive(entries));
  const first = session => session.ast().presentation.sections[0].slideIds;
  try {
    assert.deepEqual(first(doc), members);
    assert.ok(doc.apply({ kind: 'presentation.duplicateSlide', slideId: '260' }).changed);
    assert.deepEqual(first(doc), members);
    const cold = createPptxDocumentSession(name, doc.serialize());
    try {
      assert.ok(!cold.ast().presentation.slides.some(s => s.id === '261'));
      assert.deepEqual(first(cold), members);
    } finally { cold.close() }
  } finally { doc.close() }
});

test('MX-025 copying without a section preserves unrelated slide lists and honors the insertion boundary', async () => {
  const path = 'ppt/presentation.xml';
  const name = 'pptx-14-sections-outline-and-notes.pptx';
  const entries = readOoxmlArchive(sample(name));
  const foreign = '<x:sldIdLst xmlns:x="urn:test:other"><x:sldId id="256"/></x:sldIdLst>';
  writeArchiveText(entries, path, readArchiveText(entries, path).replace('<p:extLst>', '<p:extLst><p:ext uri="other">' + foreign + '</p:ext>'));
  const doc = createPptxDocumentSession(name, writeOoxmlArchive(entries));
  const deck = () => doc.ast().presentation;
  const check = (session, order, split) => {
    const model = session.ast().presentation;
    assert.deepEqual(model.slides.map(s => s.id), order);
    assert.deepEqual(model.sections.map(s => s.slideIds), [order.slice(0, split), order.slice(split)]);
    const xml = parseOoxmlXml(session.readPart(path).toString(), path);
    assert.deepEqual(findOoxmlElements(xml, 'urn:test:other', 'sldId').map(el => attr(el, 'id')), ['256']);
    assert.deepEqual(findOoxmlElements(xml, ns.powerpoint2010, 'sldId').map(el => attr(el, 'id')), order);
  };
  try {
    const order = deck().slides.map(s => s.id);
    let split = 3;
    const copy = (source, options, first) => {
      const before = [...order], prior = split;
      check(doc, before, prior);
      assert.ok(doc.apply({ kind: 'presentation.duplicateSlide', slideId: source, ...options }).changed);
      const added = deck().slides.filter(s => !order.includes(s.id));
      assert.equal(added.length, 1);
      order.splice(options.position ?? order.length, 0, added[0].id);
      if (first) split++;
      check(doc, order, split);
      assert.ok(doc.undo());
      check(doc, before, prior);
      assert.ok(doc.redo());
      check(doc, order, split);
    };
    copy('256', {}, false);
    copy('260', { position: 0 }, true);
    copy('259', { position: split }, true);
    copy('256', { position: split, sectionId: deck().sections[1].id }, false);
    await roundTrip(doc, 'section-boundaries', cold => check(cold, order, split));
  } finally { doc.close() }
});

const metadataFixture = name => 'regressions/xsd-comment-extensions/pptx-' + name + '.pptx';

test('HX-02 MX-048 revisions stay attached to their original client, missing revision history blocks saving only', async () => {
  const path = metadataFixture('vendor-design-revision-owners');
  const revisionPart = 'ppt/revisions/designer-clients.xml';
  const source = readOoxmlArchive(sample(path));
  const session = openSample(path);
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
  const path = family === 'T' ? metadataFixture('comment-change-moniker-owners') : 'pptx-37-strict-channel-survey.pptx';
  const source = readOoxmlArchive(sample(path));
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
