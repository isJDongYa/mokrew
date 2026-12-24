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

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const artifacts = resolve(process.argv[3] ?? 'dist/test-results/pptx-comments');
const importFrom = (name, path) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', name, 'dist', path)));
const { parsePptxDocument } = await importFrom('growth.document.pptx', 'engine/pptxRuntime/parser/document.js');
const { applyPptxTransaction } = await importFrom('growth.document.pptx', 'engine/pptxRuntime/editor/transaction.js');
const { compilePptxArchive } = await importFrom('growth.document.pptx', 'engine/pptxRuntime/compiler/package.js');
const { createPptxDocumentSession } = await importFrom('growth.document.pptx', 'engine/pptxRuntime/session.js');
const { readOoxmlArchive, readArchiveText } = await importFrom('document', 'opc/opc/package.js');
const { parseOoxmlPackageModel, ooxmlContentTypeForPart } = await importFrom('document', 'opc/ooxml/packageModel.js');

const file = 'pptx-52-native-review-anchors.pptx';
const legacyAuthorPart = 'ppt/review-roster.xml';
const legacyPart = 'ppt/comments/legacy-checks.xml';
const rootOne = 'ppt/comments/thread1.xml';
const rootTwo = 'ppt/comments/thread2.xml';
const authorPart = 'ppt/authors/review-roster.xml';
const original = readFileSync(join(fixtures, file));
const opened = () => createPptxDocumentSession(file, original);
const model = session => session.ast().presentation;
const thread = (session, page) => model(session).slides[page].modernComments[0];
const stamp = '2026-03-18T10:30:00.000Z';
const author = { authorName: 'Erin Lock', authorInitials: 'EL', authorProviderId: 'fictional-local', authorUserId: 'erin-lock', createdAt: stamp };
const save = (name, bytes) => {
  mkdirSync(artifacts, { recursive: true });
  writeFileSync(join(artifacts, name), bytes);
};

test('PPTX-P232/P233/P234 reads distinct legacy authors, modern replies and source anchors', async () => {
  const session = opened();
  try {
    assert.deepEqual(model(session).commentAuthors.map(({ id, name, initials, partPath }) => [id, name, initials, partPath]),
      [['0', 'Mira Quay', 'MQ', legacyAuthorPart], ['1', 'Jun Narrows', 'JN', legacyAuthorPart]]);
    assert.deepEqual(model(session).slides[0].comments.map(({ authorName, authorInitials, partPath }) => [authorName, authorInitials, partPath]),
      [['Mira Quay', 'MQ', legacyPart], ['Jun Narrows', 'JN', legacyPart]]);
    assert.deepEqual(session.serialize(), original);
    assert.deepEqual(model(session).slides[0].comments.map(({ authorId, id, position, meta }) => [authorId, id, position.x, meta.nodeId]),
      [['0', '1', 1320, 'pptx:comment:256:0:1'], ['1', '1', 1320, 'pptx:comment:256:1:1']]);
    assert.equal(thread(session, 0).authorName, 'Mira Quay');
    assert.deepEqual(thread(session, 0).anchor, { kind: 'slide', slideId: '256' });
    const firstReply = thread(session, 1).replies[0];
    assert.equal(firstReply.authorName, 'Mira Quay');
    assert.equal(firstReply.text, 'The dispatch team verified the drawing heading.');
    assert.match(firstReply.meta.sourceAnchor.locator, /ppt\/comments\/thread2\.xml#comment=.*&reply=/u);
    assert.deepEqual(thread(session, 1).anchor, { kind: 'drawing', slideId: '257', shapeId: '2', objectType: 'shape' });
    const drawing = model(session).slides[1].elements.find(shape => shape.id === '2');
    assert.equal(drawing.text, 'Picture size and selection');
    const conformance = await session.validateSchema({});
    assert.equal(conformance.invalidParts, 0);
    assert.equal(conformance.checkedParts, 21);
  } finally { session.close() }
});

test('PPTX-E325/E326/E327/E328/E329/E330 performs typed comment edits and reopens native threads', async () => {
  const session = opened();
  const add = (page, target, text) => ({ kind: 'presentation.addModernComment', slideId: page, anchor: target, text, ...author });
  const submit = command => {
    assert.equal(session.apply(command).changed, true);
  };
  try {
    const baseline = readOoxmlArchive(original);
    const prior = thread(session, 1);
    assert.throws(() => session.apply(add('257', { kind: 'drawing', shapeId: '999' }, 'Unusable anchor')), /was not found/u);
    assert.deepEqual(session.serialize(), original);
    submit(add('256', { kind: 'slide' }, 'Slide briefing accepted by the east desk.'));
    submit(add('257', { kind: 'drawing', shapeId: '2' }, 'Label reviewed in place.'));
    const byText = (page, text) => model(session).slides[page].modernComments.find(item => item.text === text);
    const first = byText(0, 'Slide briefing accepted by the east desk.');
    const object = byText(1, 'Label reviewed in place.');
    assert.deepEqual(first.anchor, { kind: 'slide', slideId: '256' });
    assert.deepEqual(object.anchor, { kind: 'drawing', slideId: '257', shapeId: '2', objectType: 'shape' });
    const context = { slideId: '257', commentId: object.id };
    submit({ ...context, kind: 'presentation.replyModernComment', text: 'The calculation transcript is attached.', ...author });
    submit({ ...context, kind: 'presentation.updateModernComment', status: 'resolved' });
    assert.equal(byText(1, object.text).status, 'resolved');
    const resolved = session.serialize();
    const closed = createPptxDocumentSession(file, resolved);
    assert.equal(model(closed).slides[1].modernComments.find(item => item.id === object.id).status, 'resolved');
    closed.close();
    submit({ ...context, kind: 'presentation.updateModernComment', status: 'active' });
    assert.equal(byText(1, object.text).status, 'active');
    submit({ slideId: '256', commentId: first.id, kind: 'presentation.deleteModernComment' });
    assert.equal(byText(0, first.text), undefined);
    assert.throws(() => session.apply({ slideId: '256', commentId: '1', kind: 'presentation.deleteComment' }), /ambiguous/u);
    submit({ slideId: '256', commentId: '1', authorId: '1', kind: 'presentation.deleteComment' });
    const saved = session.serialize();
    const native = readOoxmlArchive(saved);
    const changed = [...baseline].filter(([path, bytes]) => !Buffer.from(bytes).equals(native.get(path))).map(([path]) => path);
    assert.deepEqual(new Set(changed), new Set([authorPart, legacyPart, rootOne, rootTwo]));
    assert.deepEqual(native.get(legacyAuthorPart), baseline.get(legacyAuthorPart));
    const packageModel = parseOoxmlPackageModel(native);
    assert.equal(ooxmlContentTypeForPart(packageModel.contentTypes, rootTwo), 'application/vnd.ms-powerpoint.comments+xml');
    assert.match(readArchiveText(native, rootTwo), /<ac:spMk id="2"\s*\/>/u);
    const reopened = createPptxDocumentSession(file, saved);
    try {
      assert.deepEqual(model(reopened).commentAuthors, model(session).commentAuthors);
      assert.deepEqual(model(reopened).slides[0].comments.map(({ authorId, authorName, authorInitials, partPath }) => [authorId, authorName, authorInitials, partPath]),
        [['0', 'Mira Quay', 'MQ', legacyPart]]);
      assert.equal(thread(reopened, 1).id, prior.id);
      assert.deepEqual(thread(reopened, 1).replies, prior.replies);
      const reply = model(reopened).slides[1].modernComments.find(item => item.id === object.id);
      assert.equal(reply.status, 'active');
      const live = byText(1, object.text);
      assert.equal(reply.meta.nodeId, live.meta.nodeId);
      assert.equal(reply.replies[0].meta.nodeId, live.replies[0].meta.nodeId);
      assert.equal(reply.replies[0].text, 'The calculation transcript is attached.');
      assert.equal(reply.replies[0].authorName, 'Erin Lock');
      assert.deepEqual(reply.anchor, object.anchor);
      assert.equal((await reopened.validateSchema({})).invalidParts, 0);
      save('pptx-52-native-comments-reopened.pptx', saved);
      save('pptx-52-native-resolved-comment.pptx', resolved);
    } finally { reopened.close() }
  } finally { session.close() }
});

test('PPTX commits review edits in immutable AST, keeps source bytes, and the compiler reopens the same identities', () => {
  const parsed = parsePptxDocument(original);
  const current = { ast: parsed.ast, sourceEntries: parsed.entries, revision: 0 };
  const originals = new Map([...parsed.entries].map(([part, bytes]) => [part, Buffer.from(bytes)]));
  const change = (snapshot, command) => {
    const next = applyPptxTransaction(snapshot, command);
    assert.equal(next.sourceEntries, parsed.entries);
    assert.equal(next.result.changed, true);
    return next;
  };
  const inserted = change(current, {
    kind: 'presentation.addModernComment', slideId: '257', text: 'Text context follows the real object.',
    anchor: { kind: 'text', shapeId: '2', start: 0, length: 7 }, ...author,
  });
  const created = inserted.ast.presentation.slides[1].modernComments.at(-1);
  const context = { slideId: '257', commentId: created.id };
  assert.equal(created.meta.dirtyState, 'created');
  assert.equal(inserted.ast.presentation.slides[0], current.ast.presentation.slides[0]);
  assert.equal(inserted.ast.presentation.slides[1].elements, current.ast.presentation.slides[1].elements);
  assert.equal(inserted.ast.presentation.slides[1].modernComments[0], current.ast.presentation.slides[1].modernComments[0]);
  assert.equal(created.anchor.contextLength, 27);
  const replied = change(inserted, { ...context, kind: 'presentation.replyModernComment', text: 'Follow-up.', ...author });
  assert.deepEqual(created.replies, []);
  const replyId = replied.ast.presentation.slides[1].modernComments.at(-1).replies[0].id;
  const status = change(replied, { ...context, kind: 'presentation.updateModernComment', replyId, status: 'resolved' });
  const reacted = change(status, { ...context, kind: 'presentation.addModernCommentReaction', replyId, reactionType: 'like', ...author });
  const reactedReply = reacted.ast.presentation.slides[1].modernComments.at(-1).replies[0];
  assert.equal(reactedReply.reactions[0].type, 'like');
  const oldLegacy = current.ast.presentation.slides[0].comments[1];
  const edited = change(reacted, { kind: 'presentation.deleteComment', slideId: '256', commentId: oldLegacy.id, authorId: oldLegacy.authorId });
  assert.equal(edited.ast.presentation.slides[0].comments.length, 1);
  assert.equal(current.ast.presentation.slides[0].comments[1], oldLegacy);
  assert.deepEqual(new Map([...parsed.entries].map(([part, bytes]) => [part, Buffer.from(bytes)])), originals);
  const native = compilePptxArchive(edited.ast, parsed.entries).bytes;
  assert.deepEqual(compilePptxArchive(edited.ast, parsed.entries).bytes, native);
  const reopened = createPptxDocumentSession(file, native);
  try {
    const check = model(reopened).slides[1].modernComments.at(-1);
    assert.equal(check.meta.nodeId, created.meta.nodeId);
    assert.equal(check.replies[0].meta.nodeId, reactedReply.meta.nodeId);
    assert.equal(check.replies[0].status, 'resolved');
    assert.deepEqual(check.replies[0].reactions, reactedReply.reactions);
    assert.deepEqual(check.anchor, created.anchor);
    const removed = change(edited, { ...context, kind: 'presentation.deleteModernCommentReaction', replyId, reactionType: 'like', authorId: reactedReply.authorId });
    assert.deepEqual(removed.ast.presentation.slides[1].modernComments.at(-1).replies[0].reactions, []);
    save('pptx-52-current-ast-comment-text-anchor-and-reaction.pptx', native);
  } finally { reopened.close() }
});

test('PPTX Agent reads current comment selection and bounded replies without saving', () => {
  const session = opened();
  const read = selector => session.preview({ view: 'pptx-agent-ast', selector: { scope: 'comments', slideId: '256', ...selector } });
  try {
    const page = read({ limit: 1 });
    assert.equal(page.revision, 0);
    assert.equal(page.pptx.comments.nextOffset, 1);
    assert.equal(page.pptx.comments.items[0].kind, 'legacy');
    assert.throws(() => read({ commentId: '1' }), /ID 重复/u);
    assert.equal(read({ commentId: page.pptx.comments.items[0].nodeId }).pptx.comment.authorName, 'Mira Quay');
    const thread = model(session).slides[0].modernComments[0];
    const revision = session.apply({
      kind: 'presentation.replyModernComment', slideId: '256', commentId: thread.id, text: 'Visible to the Agent before saving.', ...author,
    }).revision;
    const reply = read({ commentId: thread.id, limit: 1 });
    assert.equal(reply.revision, revision);
    assert.equal(reply.pptx.comment.nodeId, thread.meta.nodeId);
    assert.equal(reply.pptx.replies.items[0].text, 'Visible to the Agent before saving.');
    const sameReply = model(session).slides[0].modernComments[0].replies[0];
    assert.equal(reply.pptx.replies.items[0].nodeId, sameReply.meta.nodeId);
    assert.equal(session.undo(), true);
    assert.deepEqual(session.serialize(), original);
    assert.equal(session.redo(), true);
    assert.equal(read({ commentId: thread.id }).pptx.replies.items[0].nodeId, sameReply.meta.nodeId);
  } finally { session.close() }
});

test('PPTX compiles modern comments copied from an edited slide and removes deleted-slide changes', () => {
  const session = opened();
  try {
    const source = model(session).slides[1];
    const existing = source.modernComments[0];
    session.apply({ kind: 'presentation.updateModernComment', slideId: source.id, commentId: existing.id, status: 'resolved' });
    session.apply({
      kind: 'presentation.addModernComment', slideId: source.id, text: 'Copy from the current reply tree.',
      anchor: { kind: 'drawing', shapeId: '2' }, ...author,
    });
    const added = model(session).slides[1].modernComments.at(-1);
    session.apply({ kind: 'presentation.replyModernComment', slideId: source.id, commentId: added.id, text: 'Copy this reply.', ...author });
    session.apply({ kind: 'presentation.duplicateSlide', slideId: source.id, name: 'Review copy' });
    const anticipated = model(session).slides.at(-1);
    assert.equal(anticipated.modernComments[0].status, 'resolved');
    assert.equal(anticipated.modernComments.at(-1).replies[0].text, 'Copy this reply.');
    session.apply({ kind: 'presentation.deleteSlide', slideId: source.id });
    const bytes = session.serialize();
    const reopened = createPptxDocumentSession(file, bytes);
    try {
      const copy = model(reopened).slides.at(-1);
      assert.equal(copy.id, anticipated.id);
      assert.equal(copy.modernComments[0].id, anticipated.modernComments[0].id);
      assert.equal(copy.modernComments[0].status, 'resolved');
      assert.equal(copy.modernComments.at(-1).id, anticipated.modernComments.at(-1).id);
      assert.deepEqual(copy.modernComments.at(-1).anchor, anticipated.modernComments.at(-1).anchor);
      assert.equal(copy.modernComments.at(-1).replies[0].id, anticipated.modernComments.at(-1).replies[0].id);
      save('pptx-52-current-ast-comments-duplicated-reopened.pptx', bytes);
    } finally { reopened.close() }
  } finally { session.close() }
});

test('PPTX rejects an ambiguous Office text anchor against the current AST before committing', () => {
  const session = opened();
  try {
    session.apply({ kind: 'presentation.setShapeText', slideId: '257', shapeId: '3',
      paragraphs: [{ runs: [{ text: 'Picture size and selection' }] }] });
    const before = session.ast();
    const revision = session.state().revision;
    assert.throws(() => session.apply({
      kind: 'presentation.addModernComment', slideId: '257', text: 'An Office text anchor has no shape identifier.',
      anchor: { kind: 'text', shapeId: '2', start: 0, length: 5 }, ...author,
    }), /text anchor context hash is ambiguous/u);
    assert.equal(session.ast(), before);
    assert.equal(session.state().revision, revision);
  } finally { session.close() }
});

test('PPTX Strict slide saves the Microsoft comment extension with its own namespace and removes the last thread', async () => {
  const strictName = 'pptx-37-strict-channel-survey.pptx';
  const session = createPptxDocumentSession(strictName, readFileSync(join(fixtures, strictName)));
  try {
    assert.equal(model(session).conformance, 'strict');
    const slide = model(session).slides[0];
    session.apply({ kind: 'presentation.addModernComment', slideId: slide.id,
      anchor: { kind: 'slide' }, text: 'Strict slide with a Microsoft comment extension.', ...author });
    const created = model(session).slides[0].modernComments[0];
    session.apply({ kind: 'presentation.updateModernComment', slideId: slide.id,
      commentId: created.id, text: 'Revised Strict extension comment.' });
    const saved = session.serialize();
    const reopened = createPptxDocumentSession(strictName, saved);
    try {
      assert.equal(model(reopened).conformance, 'strict');
      const native = model(reopened).slides[0].modernComments[0];
      assert.equal(native.id, created.id);
      assert.equal(native.text, 'Revised Strict extension comment.');
      const relation = /<p188:commentRel[^>]+>/u.exec(reopened.readPart(slide.partPath).toString())?.[0];
      assert.match(relation, /xmlns:r="http:\/\/schemas.openxmlformats.org\/officeDocument\/2006\/relationships"/u);
      assert.match(reopened.readPart(native.partPath).toString(), /xmlns:a="http:\/\/schemas.openxmlformats.org\/drawingml\/2006\/main"/u);
      assert.equal((await reopened.validateSchema({})).invalidParts, 0);
      save('pptx-37-strict-modern-comment-reopened.pptx', saved);
    } finally { reopened.close() }
    session.apply({ kind: 'presentation.deleteModernComment', slideId: slide.id, commentId: created.id });
    const removed = createPptxDocumentSession(strictName, session.serialize());
    try {
      assert.deepEqual(model(removed).modernCommentAuthors, []);
      assert.deepEqual(model(removed).slides[0].modernComments, []);
    } finally { removed.close() }
  } finally { session.close() }
});

const multiName = 'regressions/modern-comments/pptx-52-optional-body-multi-monikers.pptx';
const multiPart = 'ppt/comments/thread2.xml';
const multiId = '257';
const drawingId = '{67D18DC0-BD0A-4EF5-9E89-41A2410AA183}';
const textId = '{67D18DC0-BD0A-4EF5-9E89-41A2410AA18A}';
const omittedId = '{67D18DC0-BD0A-4EF5-9E89-41A2410AA18B}';
const openMulti = () => createPptxDocumentSession(multiName, readFileSync(join(fixtures, multiName)));
const multiThread = (session, id, slideId = multiId) =>
  model(session).slides.find(slide => slide.id === slideId).modernComments.find(comment => comment.id === id);

test('PPTX parses optional thread and reply text and every ordered DrawingML and text moniker', async () => {
  const session = openMulti();
  try {
    const drawing = multiThread(session, drawingId);
    assert.equal(Object.hasOwn(drawing, 'text'), false);
    assert.equal(Object.hasOwn(drawing.replies[0], 'text'), false);
    assert.equal(drawing.replies[1].text, '');
    assert.deepEqual(drawing.position, { x: 1200, y: 3400 });
    assert.deepEqual(drawing.anchor, { kind: 'multiple', targets: [
      { kind: 'drawing', slideId: multiId, shapeId: '2', objectType: 'shape' },
      { kind: 'drawing', slideId: multiId, shapeId: '5', objectType: 'picture' },
    ] });
    const text = multiThread(session, textId);
    assert.equal(text.anchor.kind, 'multiple');
    assert.deepEqual(text.anchor.targets, [
      { kind: 'text', slideId: multiId, shapeId: '2', start: 0, length: 7, contextLength: 27, contextHash: 838292189 },
      { kind: 'text', slideId: multiId, shapeId: '3', wholeShape: true, start: 0, length: 42, contextLength: 42, contextHash: 799898862 },
      { kind: 'text', slideId: multiId, start: 2, length: 0 },
    ]);
    assert.deepEqual(multiThread(session, omittedId).anchor, { kind: 'omitted' });
    const read = selector => session.preview({ view: 'pptx-agent-ast', selector: { scope: 'comments', slideId: multiId, ...selector } }).pptx;
    const page = read({ limit: 1 });
    assert.deepEqual(page.comments.items[0].anchor, drawing.anchor);
    assert.equal(page.comments.nextOffset, 1);
    assert.equal(Object.hasOwn(page.comments.items[0], 'text'), false);
    assert.deepEqual(read({ snapshot: session.preview({ view: 'pptx-agent-ast' }).snapshot, offset: 1, limit: 1 }).comments.items[0].anchor, text.anchor);
    const notes = read({ commentId: drawing.meta.nodeId, limit: 1 });
    assert.equal(notes.replies.nextOffset, 1);
    assert.equal(Object.hasOwn(notes.replies.items[0], 'text'), false);
    assert.equal(read({ commentId: drawing.id, snapshot: session.preview({ view: 'pptx-agent-ast' }).snapshot, offset: 1, limit: 1 }).replies.items[0].text, '');
    assert.deepEqual(session.serialize(), readFileSync(join(fixtures, multiName)));
    assert.equal((await session.validateSchema({})).invalidParts, 0);
  } finally { session.close() }
});

test('PPTX preserves all monikers and missing bodies through slide and thread edits, then remaps every copy target', () => {
  const session = openMulti();
  try {
    const drawing = multiThread(session, drawingId);
    const text = multiThread(session, textId);
    const sourceBytes = session.readPart(multiPart);
    session.apply({ kind: 'presentation.setNotesText', slideId: '256', paragraphs: [{ runs: [{ text: 'Native notes edit outside the review page.' }] }] });
    assert.deepEqual(session.readPart(multiPart), sourceBytes);
    session.apply({ kind: 'presentation.updateModernComment', slideId: multiId, commentId: drawingId, status: 'resolved' });
    const edited = session.serialize();
    const reopened = createPptxDocumentSession(multiName, edited);
    try {
      assert.deepEqual(multiThread(reopened, drawingId).anchor, drawing.anchor);
      assert.deepEqual(multiThread(reopened, textId).anchor, text.anchor);
      assert.equal(multiThread(reopened, drawingId).status, 'resolved');
      assert.equal(Object.hasOwn(multiThread(reopened, drawingId), 'text'), false);
      assert.equal(Object.hasOwn(multiThread(reopened, drawingId).replies[0], 'text'), false);
      assert.equal(multiThread(reopened, drawingId).replies[1].text, '');
      assert.deepEqual(multiThread(reopened, omittedId).anchor, { kind: 'omitted' });
      assert.match(reopened.readPart(multiPart).toString(), /<ac:txMkLst><pc:docMk\s*\/>.*<ac:spMk id="3"\s*\/><\/ac:txMkLst>/u);
      save('pptx-52-optional-body-multi-monikers-reopened.pptx', edited);
    } finally { reopened.close() }
    session.apply({ kind: 'presentation.duplicateSlide', slideId: multiId });
    const duplicate = model(session).slides.at(-1);
    const compiled = createPptxDocumentSession(multiName, session.serialize());
    try {
      const rendered = model(compiled).slides.at(-1);
      assert.deepEqual(duplicate.modernComments.map(comment => comment.anchor), rendered.modernComments.map(comment => comment.anchor));
      for (const thread of rendered.modernComments.filter(item => item.anchor.kind === 'multiple')) {
        assert.ok(thread.anchor.targets.every(target => target.slideId === duplicate.id));
      }
    } finally { compiled.close() }
  } finally { session.close() }
});

test('PPTX compiles AST edits that change optional thread and reply text and multi-target anchors', () => {
  const session = openMulti();
  try {
    const page = multiThread(session, drawingId);
    const existingReply = page.replies[0];
    const originalText = multiThread(session, textId);
    const draw = shapeId => ({ kind: 'drawing', shapeId });
    const initialRevision = session.state().revision;
    assert.throws(() => session.apply({ kind: 'presentation.updateModernComment', slideId: multiId, commentId: drawingId,
      anchor: { kind: 'multiple', targets: [draw('2'), { kind: 'text', shapeId: '3', wholeShape: true }] } }), /multiple modern comment anchors/u);
    assert.equal(session.state().revision, initialRevision);
    session.apply({ kind: 'presentation.updateModernComment', slideId: multiId, commentId: drawingId,
      anchor: { kind: 'multiple', targets: [draw('5'), draw('3')] }, text: 'New optional review text.' });
    session.apply({ kind: 'presentation.updateModernComment', slideId: multiId, commentId: drawingId,
      replyId: existingReply.id, text: 'Added to a previously bodyless reply.' });
    session.apply({ kind: 'presentation.updateModernComment', slideId: multiId, commentId: textId, text: null });
    session.apply({ kind: 'presentation.replyModernComment', slideId: multiId, commentId: drawingId, ...author });
    session.apply({ kind: 'presentation.addModernComment', slideId: multiId, ...author, anchor: { kind: 'multiple', targets: [
      { kind: 'text', shapeId: '3', wholeShape: true }, { kind: 'text', shapeId: '2', start: 8, length: 4 },
    ] } });
    const current = multiThread(session, drawingId);
    const authored = model(session).slides.find(slide => slide.id === multiId).modernComments.at(-1);
    const archived = session.serialize();
    const reopened = createPptxDocumentSession(multiName, archived);
    try {
      const savedDrawing = multiThread(reopened, drawingId);
      assert.deepEqual(savedDrawing.anchor, current.anchor);
      assert.deepEqual(savedDrawing.anchor.targets.map(target => target.shapeId), ['5', '3']);
      assert.equal(savedDrawing.text, 'New optional review text.');
      assert.equal(savedDrawing.replies[0].text, 'Added to a previously bodyless reply.');
      assert.equal(Object.hasOwn(savedDrawing.replies.at(-1), 'text'), false);
      assert.deepEqual(multiThread(reopened, textId).anchor, originalText.anchor);
      assert.equal(Object.hasOwn(multiThread(reopened, textId), 'text'), false);
      assert.deepEqual(multiThread(reopened, authored.id).anchor, authored.anchor);
      assert.equal(Object.hasOwn(multiThread(reopened, authored.id), 'text'), false);
      save('pptx-52-recompiled-multi-moniker-comment-edits.pptx', archived);
    } finally { reopened.close() }
  } finally { session.close() }
});
