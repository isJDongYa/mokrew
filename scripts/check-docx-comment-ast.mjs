import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import { compileDocxArchive } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/compiler/package.js';
import { createDocxDocumentSession as open } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';
import { readOoxmlArchive } from '../dist/tree/node_modules/@mokrew/document/dist/opc/opc/package.js';

const fixtureRoot = resolve(process.argv[2] ?? '../../test_echo_code/test1');
const output = process.argv[3];
const thread = 'docx-27-spillway-relay-comment-threads.docx';
const strict = 'docx-37-canal-service-notice-strict.docx';
const reviewers = 'docx-91-reviewer-presence-register.docx';
const layout = '__echoink_document_fixtures__/docx';
const body = 'word/document.xml';
const comments = 'word/comments.xml';
const extended = 'word/commentsExtended.xml';
const identities = 'word/commentsIds.xml';
const tasks = 'word/tasks.xml';
const person = 'word/review/panel-people.xml';
const date = '2026-08-28T19:00:00Z';
const actor = { userId: 'Nora:review-27', userName: 'Nora Lew', userProvider: 'AD' };
const assignee = { userId: 'Dara:review-27', userName: 'Dara Voss', userProvider: 'AD' };
const source = name => readFileSync(join(fixtureRoot, layout, name));
const part = (session, path) => session.ast().xmlParts.find(item => item.path === path);
const byId = (session, id) => session.ast().word.comments.find(item => item.id === id);
const anchoredAt = ({ startParagraphId, startOffset, endParagraphId, endOffset }) => [startParagraphId, startOffset, endParagraphId, endOffset];
const xml = (snapshot, path) => Buffer.from(snapshot[path]).toString();
const add = (startParagraphId, startOffset, endParagraphId, endOffset) => ({ kind: 'word.addComment', startParagraphId,
  startOffset, endParagraphId, endOffset, author: actor.userName, date, text: 'Check relay wording against the register.' });
const reply = id => ({ kind: 'word.replyComment', commentId: id, author: 'Inez Ramos', date, text: 'Checked on the printed register.' });
const resolveThread = (id, resolved) => ({ kind: 'word.setCommentResolved', commentId: id, resolved });

function applied(session, command) {
  const receipt = session.apply(command);
  assert.equal(receipt.changed, true);
  assert.equal(session.state().legacyFallbackCount, 0);
  return receipt;
}

function compileAndReopen(session, input, evidenceName) {
  const snapshot = session.ast();
  const saved = session.save();
  const members = unzipSync(saved);
  assert.deepEqual(unzipSync(compileDocxArchive(snapshot, readOoxmlArchive(input))), members);
  if (output) {
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, evidenceName), saved);
  }
  return { reopened: open(evidenceName, saved), members };
}

test('DOCX compiles edited comment anchors, identities and thread state directly from current AST parts', () => {
  const input = source(thread);
  const session = open(thread, input);
  const initial = session.ast();
  const selection = add('word:para:2700010E', 19, 'word:para:2700010D', 27);
  const batch = { kind: 'document.batch', commands: [selection, reply('91'), resolveThread('91', true)] };
  assert.throws(() => session.apply({ ...batch, commands: [...batch.commands, reply('91')] }), /Reopen the DOCX comment/u);
  assert.equal(session.ast(), initial);
  assert.deepEqual(session.save(), input);
  assert.deepEqual([...applied(session, batch).changedParts].sort(), [comments, extended, identities, body].sort());
  for (const path of [body, comments, extended, identities]) assert.equal(part(session, path)?.modified, true, path);
  assert.deepEqual(anchoredAt(byId(session, '91')), ['word:para:2700010D', 27, 'word:para:2700010E', 19]);
  assert.deepEqual(anchoredAt(byId(session, '92')), anchoredAt(byId(session, '91')));
  assert.equal(byId(session, '92').replyToCommentId, '91');
  assert.equal(byId(session, '91').resolved, true);
  const originalDurable = byId(session, '92').durableId;
  const mainBeforeMetadata = session.ast().mainPart;
  const extentBeforeMetadata = part(session, extended);
  const newText = 'Checked again with the reviewer’s copy.';
  assert.deepEqual(applied(session, { kind: 'word.updateComment', commentId: '92', author: 'Inez Ramos', initials: 'IR', text: newText }).changedParts, [comments]);
  assert.equal(session.ast().mainPart, mainBeforeMetadata);
  assert.equal(part(session, extended), extentBeforeMetadata);
  assert.equal(byId(session, '92').durableId, originalDurable);
  assert.deepEqual(applied(session, resolveThread('92', false)).changedParts, [extended]);
  assert.equal(session.apply(resolveThread('91', false)).changed, false);
  assert.equal(session.ast().mainPart, mainBeforeMetadata);
  const { reopened } = compileAndReopen(session, input, 'docx-27-comments-ast-reopened.docx');
  assert.equal(byId(reopened, '92').text, newText);
  assert.equal(byId(reopened, '92').initials, 'IR');
  assert.equal(byId(reopened, '92').durableId, originalDurable);
  assert.deepEqual(anchoredAt(byId(reopened, '91')), anchoredAt(byId(session, '91')));
  assert.equal(Boolean(byId(reopened, '91').resolved), false);
});

test('DOCX comment task events and cascading removal keep one history and the matching durable ID', () => {
  const input = source(thread);
  const session = open(thread, input);
  const original = session.ast();
  const context = { actor, time: date };
  const anchor = byId(session, '42').durableId;
  const create = { kind: 'word.createCommentTask', ...context, commentId: '42', title: 'Verify relay', assignees: [assignee], priority: 3 };
  assert.ok(applied(session, create).changedParts.includes(tasks));
  assert.equal(session.ast().mainPart, original.mainPart);
  const id = session.ast().word.tasks[0].id;
  const item = () => session.ast().word.tasks.find(task => task.id === id);
  assert.deepEqual([item().title, item().commentDurableId, item().priority], [create.title, anchor, 3]);
  assert.deepEqual(item().assignees, [assignee]);
  const progress = { kind: 'word.updateCommentTask', ...context, taskId: id, percentComplete: 75, title: 'Verified' };
  assert.deepEqual(applied(session, progress).changedParts, [tasks]);
  const progressEvent = item().history.find(event => event.type === 'progress');
  const preUndo = session.ast();
  assert.throws(() => session.apply({ kind: 'word.undoCommentTaskEvent', ...context, taskId: id, eventId: 'absent' }), /event was not found/u);
  assert.equal(session.ast(), preUndo);
  assert.deepEqual(applied(session, { kind: 'word.undoCommentTaskEvent', ...context, taskId: id, eventId: progressEvent.id }).changedParts, [tasks]);
  assert.equal(item().title, 'Verified');
  assert.equal(item().percentComplete, 0);
  assert.equal(item().history.find(event => event.id === progressEvent.id).undone, true);
  assert.equal(session.ast().mainPart, original.mainPart);
  const savedTask = compileAndReopen(session, input, 'docx-27-comment-task-ast.docx');
  assert.deepEqual(savedTask.reopened.ast().word.tasks, session.ast().word.tasks);
  assert.match(xml(savedTask.members, tasks), /<t:Undo id=/u);
  const savedWithTask = session.ast();
  assert.deepEqual(applied(session, { kind: 'word.deleteComment', commentId: '42' }).changedParts, [body, comments, extended, identities, tasks].sort());
  assert.ok(session.ast().word.tasks.every(task => task.id !== id));
  for (const deleted of ['42', '43', '44']) assert.equal(byId(session, deleted), undefined);
  assert.equal(byId(session, '90').durableId, '7D27005A');
  assert.ok(session.undo());
  assert.equal(session.ast(), savedWithTask);
  assert.ok(session.redo());
  const savedDelete = compileAndReopen(session, input, 'docx-27-comment-task-deleted-ast.docx');
  assert.deepEqual(savedDelete.reopened.ast().word.tasks, []);
  assert.doesNotMatch(xml(savedDelete.members, identities), new RegExp(anchor, 'u'));
  assert.deepEqual(savedDelete.members['word/styles.xml'], unzipSync(input)['word/styles.xml']);
});

test('DOCX extends previously authored task histories without modifying their comment or OPC parts', () => {
  for (const surface of ['desktop', 'web']) {
    const fixture = `sample1-comment-tasks-${surface}-e2e.docx`;
    const input = readFileSync(join(fixtureRoot, '__echoink_docx_e2e__', fixture));
    const session = open(fixture, input);
    const initial = session.ast();
    const [before] = initial.word.tasks;
    const originalParts = unzipSync(input);
    assert.ok(before.history.some(event => event.type === 'undo'));
    const receipt = applied(session, { kind: 'word.updateCommentTask', taskId: before.id, actor, time: date, percentComplete: 74 });
    assert.deepEqual(receipt.changedParts, [tasks]);
    assert.equal(session.ast().mainPart, initial.mainPart);
    assert.equal(part(session, tasks).modified, true);
    const { reopened, members } = compileAndReopen(session, input, `sample1-${surface}-task-history-ast.docx`);
    const [after] = reopened.ast().word.tasks;
    assert.equal(after.percentComplete, 74);
    assert.equal(after.commentDurableId, before.commentDurableId);
    assert.deepEqual(after.history.slice(0, -1), before.history);
    for (const path of Object.keys(originalParts).filter(path => path !== tasks)) assert.deepEqual(members[path], originalParts[path], path);
  }
});

test('DOCX Strict creates and writes back native comments relationships and preservation of native people records', async () => {
  const strictInput = source(strict);
  const session = open(strict, strictInput);
  const para = session.ast().word.blocks.find(block => block.type === 'paragraph');
  const receipt = applied(session, { kind: 'document.batch', commands: [
    add(para.id, 0, para.id, 6), reply('0'),
    { kind: 'word.createCommentTask', actor, time: date, commentId: '0', title: 'Review Strict title' },
  ] });
  assert.deepEqual([...receipt.changedParts].sort(),
    ['[Content_Types].xml', '_rels/brief.xml.rels', 'brief.xml', 'comments.xml', 'commentsExtended.xml', 'commentsIds.xml', 'tasks.xml'].sort());
  const { reopened, members } = compileAndReopen(session, strictInput, 'docx-37-comment-task-strict-ast.docx');
  assert.equal(reopened.ast().word.documentFamily, 'strict');
  assert.equal(reopened.ast().word.tasks[0].commentId, '0');
  assert.equal(byId(reopened, '1').replyToCommentId, '0');
  const relationships = reopened.ast().container.relationshipSets.find(set => set.sourcePart === 'brief.xml').relationships;
  assert.equal(relationships.filter(relation => relation.type.endsWith('/comments')).length, 1);
  assert.equal(relationships.find(relation => relation.type.endsWith('/comments')).type,
    'http://purl.oclc.org/ooxml/officeDocument/relationships/comments');
  assert.match(xml(members, 'comments.xml'), /xmlns:w="http:\/\/purl\.oclc\.org\/ooxml\/wordprocessingml\/main"/u);
  assert.deepEqual((await reopened.validateSchema()).issues, []);

  const reviewerInput = source(reviewers);
  const review = open(reviewers, reviewerInput);
  const previousPeople = part(review, person);
  assert.ok(previousPeople, 'people part is represented in the current AST');
  applied(review, resolveThread('0', true));
  assert.equal(part(review, person), previousPeople);
  const nativePeople = compileAndReopen(review, reviewerInput, 'docx-91-reviewer-directory-ast.docx');
  assert.deepEqual(nativePeople.members[person], unzipSync(reviewerInput)[person]);
  assert.deepEqual(nativePeople.reopened.ast().word.people, review.ast().word.people);
});
