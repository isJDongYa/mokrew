import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const artifacts = resolve(process.argv[3] ?? 'dist/test-results/pptx-comments');
const importFrom = (name, path) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', name, 'dist', path)));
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
    assert.equal(session.state().legacyFallbackCount, 0);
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
      assert.equal(reply.replies[0].text, 'The calculation transcript is attached.');
      assert.equal(reply.replies[0].authorName, 'Erin Lock');
      assert.deepEqual(reply.anchor, object.anchor);
      assert.equal((await reopened.validateSchema({})).invalidParts, 0);
      save('pptx-52-native-comments-reopened.pptx', saved);
      save('pptx-52-native-resolved-comment.pptx', resolved);
    } finally { reopened.close() }
  } finally { session.close() }
});
