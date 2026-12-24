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
import { documentCheck, installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync, zipSync } from 'fflate';

const checkFiles = documentCheck('docx', 'comment-ast');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');

const fixtureRoot = checkFiles.root;
const output = checkFiles.output;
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
  return receipt;
}

function compileAndReopen(session, input, evidenceName) {
  const snapshot = session.ast();
  const saved = session.save();
  const members = unzipSync(saved);
  assert.deepEqual(unzipSync(compileDocxArchive(snapshot, readOoxmlArchive(input))), members);
  writeFileSync(join(output, evidenceName), saved);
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

// D038 has separate discussions 42→43/44 and 14→18. The latter already
// contains a resolved parent and an unresolved reply. Keep unrelated mixed
// states intact even when a different discussion is closed or reopened.
function reviewCopy(edit, path = extended) {
  const members = unzipSync(source(thread));
  const before = xml(members, path);
  const after = edit(before);
  assert.notEqual(before, after);
  members[path] = Buffer.from(after);
  return zipSync(members);
}

test('DOCX resolves only the selected discussion, including nested replies and mixed states', () => {
  const input = reviewCopy(s => s.replace('w15:paraIdParent="2700B2A1"', 'w15:paraIdParent="2700b2c0" w15:done="1"')
    .replace('</w15:commentsEx>', '<x:commentEx xmlns:x="urn:foreign" w15:paraId="2700B2A1" w15:done="1"/>' +
      '<w15:commentEx w15:paraId="0100DEAD" w15:paraIdParent="2700B2A1" w15:done="1"/>' +
      '<w15:commentEx w15:done="1"/>' +
      '</w15:commentsEx>'));
  const session = open(thread, input);
  try {
    const original = session.ast();
    const states = s => ['42', '43', '44', '14', '18'].map(id => Number(!!byId(s, id).resolved));
    assert.deepEqual(states(session), [0, 1, 0, 1, 0]);
    const before = unzipSync(input);
    const strip = ast => ast.word.comments.map(({ resolved, ...comment }) => comment);
    const check = (label, expected) => {
      assert.deepEqual(states(session), expected);
      for (const mode of ['incremental', 'full']) {
        const bytes = compileDocxArchive(session.ast(), readOoxmlArchive(input), mode);
        const cold = open(thread, bytes);
        try {
          assert.deepEqual(states(cold), expected);
          assert.equal(byId(cold, '43').replyToCommentId, '44');
          assert.equal(byId(cold, '44').replyToCommentId, '42');
          assert.deepEqual(strip(cold.ast()), strip(original));
          const after = unzipSync(bytes);
          if (mode === 'incremental') for (const key of Object.keys(before)) {
            if (key !== extended) assert.deepEqual(after[key], before[key], key);
          }
          assert.match(xml(after, extended), /<x:commentEx [^>]*w15:done="1"/u);
          assert.match(xml(after, extended), /w15:paraId="0100DEAD" [^>]*w15:done="1"/u);
          assert.match(xml(after, extended), /<w15:commentEx w15:done="1"\/>/u);
          writeFileSync(join(output, 'discussion-' + label + '-' + mode + '.docx'), bytes);
        } finally { cold.close(); }
      }
    };
    const history = [original];
    for (const [id, done, label, expected] of [
      ['43', false, 'reopen-child', [0, 0, 0, 1, 0]],
      ['42', true, 'close', [1, 1, 1, 1, 0]],
      ['14', true, 'finish-partial', [1, 1, 1, 1, 1]],
      ['44', false, 'reopen', [0, 0, 0, 1, 1]],
    ]) {
      const command = resolveThread(id, done);
      assert.deepEqual(applied(session, command).changedParts, [extended]);
      history.push(session.ast());
      assert.equal(session.apply(command).changed, false);
      assert.strictEqual(session.ast(), history.at(-1));
      check(label, expected);
    }
    for (const snapshot of history.slice(0, -1).reverse()) {
      assert.ok(session.undo());
      assert.strictEqual(session.ast(), snapshot);
    }
    assert.deepEqual(Buffer.from(session.serialize()), Buffer.from(input));
    for (const snapshot of history.slice(1)) {
      assert.ok(session.redo());
      assert.strictEqual(session.ast(), snapshot);
    }
    check('redo', [0, 0, 0, 1, 1]);
  } finally { session.close(); }
});

test('DOCX refuses an ambiguous or disconnected discussion without changing its source', () => {
  for (const [path, from, to, id, problem] of [
    [comments, '2700B5A0', '2700B2A1', '42', /Ambiguous DOCX comment paragraph identifiers/u],
    [comments, 'w:id="90"', 'w:id="42"', '42', /DOCX comment was not found: 42/u],
    [extended, 'w15:paraIdParent="2700B2A1"', 'w15:paraIdParent="2700DEAD"', '43', /Missing or ambiguous DOCX comment parent/u],
    [extended, 'w15:done="0"', 'w15:done="other"', '42', /Invalid DOCX comment resolution state/u],
    [extended, 'w15:done="0"', 'w15:paraIdParent="2700B2B0"', '43', /DOCX comment thread contains a cycle/u],
    [extended, '</w15:commentsEx>', '<w15:commentEx w15:paraId="2700B2B0" w15:paraIdParent="2700B070"/></w15:commentsEx>', '42', /Ambiguous DOCX comment thread ownership/u],
  ]) {
    const input = reviewCopy(s => s.replace(from, to), path);
    const session = open(thread, input);
    try {
      const before = session.ast();
      assert.throws(() => session.apply(resolveThread(id, true)), problem);
      assert.strictEqual(session.ast(), before);
      assert.deepEqual(Buffer.from(session.save()), Buffer.from(input));
    } finally { session.close(); }
  }
});

test('DOCX leaves unrelated cyclic replies and foreign extensions intact when creating a missing parent state', () => {
  const input = reviewCopy(s => s
    .replace('<w15:commentEx w15:paraId="2700B2A1" w15:done="0"/>',
      '<x:commentEx xmlns:x="urn:foreign" w15:paraId="2700B2A1" w15:done="0"/>')
    .replace('w15:paraId="2700B0E0"', 'w15:paraId="2700B0E0" w15:paraIdParent="2700B120"')
    .replaceAll('w15:', 'review:').replace('xmlns:w15=', 'xmlns:review='));
  const session = open(thread, input);
  try {
    const cycle = s => ['14', '18'].map(id => [byId(s, id).replyToCommentId, !!byId(s, id).resolved]);
    assert.deepEqual(cycle(session), [['18', true], ['14', false]]);
    assert.deepEqual(applied(session, resolveThread('42', true)).changedParts, [extended]);
    for (const mode of ['incremental', 'full']) {
      const bytes = compileDocxArchive(session.ast(), readOoxmlArchive(input), mode);
      const cold = open(thread, bytes);
      try {
        assert.deepEqual(cycle(cold), cycle(session));
        for (const id of ['42', '43', '44']) assert.equal(byId(cold, id).resolved, true);
        const value = xml(unzipSync(bytes), extended);
        assert.match(value, /<x:commentEx [^>]*review:done="0"/u);
        assert.match(value, /review:paraId="2700B2B0"[^>]*review:done="1"/u);
      } finally { cold.close(); }
    }
    applied(session, {kind:'word.deleteComment', commentId:'43'});
    assert.equal(byId(session, '43'), undefined);
    assert.equal(byId(session, '42').resolved, true);
    assert.equal(byId(session, '44').resolved, true);
  } finally { session.close(); }
});

test('DOCX edits comment text without flattening paragraphs, runs, line breaks or reply identities', () => {
  const styled = reviewCopy(x => x.replace('Confirm the correct relay',
    'Confirm the</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve"> correct</w:t></w:r><w:r><w:t xml:space="preserve"> relay')
    .replace('station log.</w:t></w:r>', 'station log.</w:t></w:r><w:bookmarkStart w:id="7" w:name="Label"/><w:bookmarkEnd w:id="7"/>')
    .replace('Use the same label', 'Use the</w:t><w:br w:type="textWrapping"/><w:t>same label'), comments);
  for (const [name, input] of [['native',source(thread)], ['styled',styled]]) {
    const s = open(thread, input);
    try {
      const original = s.ast(), root = byId(s,'42'), before = unzipSync(input);
      const expected = root.text.replace('correct','confirmed').replace('station log.', 'dispatch log.');
      const check = current => {
        const c = byId(current,'42');
        assert.equal(c.text,expected);
        assert.equal(current.read({scope:'comments',id:'42'}).word.comment.text,expected);
        assert.equal(c.commentParagraphId,'2700B2A1');
        assert.equal(c.durableId,root.durableId);
        assert.deepEqual(anchoredAt(c),anchoredAt(root));
        assert.deepEqual(current.ast().word.comments.filter(x=>x.id!=='42'),original.word.comments.filter(x=>x.id!=='42'));
      };
      for (const text of [root.text.replace('correct','confirmed'), expected]) {
        const prior = s.ast();
        assert.deepEqual(applied(s,{kind:'word.updateComment',commentId:'42',text}).changedParts,[comments]);
        const modified = s.ast();
        assert.equal(s.undo(),true);assert.strictEqual(s.ast(),prior);
        assert.equal(s.redo(),true);assert.strictEqual(s.ast(),modified);
      }
      check(s);
      for (const mode of ['incremental','full']) {
        const bytes = compileDocxArchive(s.ast(), readOoxmlArchive(input), mode);
        const members = unzipSync(bytes);
        const markup = parts => xml(parts,comments).match(/<w:comment [^>]*w:id="42"[\s\S]*?<\/w:comment>/u)[0];
        assert.equal(markup(members),markup(before).replace('correct','confirmed').replace('station log.','dispatch log.'));
        if (mode==='incremental') for (const key of Object.keys(before)) {
          if (key!==comments) assert.deepEqual(members[key],before[key],key);
        }
        const cold = open(thread,bytes);
        try { check(cold); } finally { cold.close(); }
        writeFileSync(join(output,'comment-'+name+'-'+mode+'.docx'),bytes);
      }
    } finally { s.close(); }
  }
});

test('DOCX refuses destructive comment text changes around fields, tracked edits, bookmarks and foreign data', () => {
  const content = '<w:r><w:t>Use the same label in the station log.</w:t></w:r>';
  const marker = '<w:bookmarkStart w:id="7" w:name="Label"/><w:bookmarkEnd w:id="7"/>';
  const split = content.replace('same label','same</w:t></w:r>'+marker+'<w:r><w:t> label');
  for (const [replacement, collapse] of [
    ['<w:fldSimple w:instr="DATE">'+content+'</w:fldSimple>', false],
    ['<w:ins w:id="1" w:author="Editor">'+content+'</w:ins>', false],
    [split, false], [content+marker, true],
    ['<x:future xmlns:x="urn:unknown"/>'+content, true],
  ]) {
    const input = Buffer.from(reviewCopy(x => x.replace(content, replacement), comments));
    const s = open(thread,input);
    try {
      const snapshot = s.ast(), history = s.historyUsage();
      const text = collapse ? 'One line.' : 'New first line.\nEntirely different second line.';
      assert.throws(()=>s.apply({kind:'word.updateComment',commentId:'42',text}), /comment contains a protected structure/u);
      assert.strictEqual(s.ast(),snapshot);
      assert.deepEqual(s.historyUsage(),history);
      assert.deepEqual(s.save(),input);
    } finally { s.close(); }
  }
});
