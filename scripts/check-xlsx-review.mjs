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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

export const xlsxReviewFixture = 'xlsx-56-notes-and-threaded-review.xlsx';
if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) await verify();

async function verify() {
  const fixtureDir = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
  const output = resolve(process.argv[3] ?? 'dist/test-results/xlsx-review');
  const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
  const path = join(fixtureDir, xlsxReviewFixture);
  const bytes = readFileSync(path);
  const engine = join(tree, 'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
  const { createXlsxDocumentSession: open } = await import(pathToFileURL(engine));
  const source = open(path, bytes);
  const [inventory, deliveries] = source.ast().workbook.sheets.map(sheet => sheet.id);
  const worksheet = (workbook, id = inventory) => workbook.ast().worksheets.get(id);
  const note = (workbook, reference = 'B4') => worksheet(workbook).comments.find(item => item.reference === reference);
  const conversation = (workbook, cell = 'B8') => worksheet(workbook).reviewConversations.find(item => item.reference === cell);
  const original = worksheet(source);
  const old = conversation(source);
  const root = old.messages[0].id;
  const dispatch = old.messages[1].id;
  assert.equal(old.messages[2].reference, undefined);
  assert.equal(old.messages[2].parentId, dispatch);

  const fixedTime = '2026-12-02T12:15:00.000Z';
  const author = { displayName: 'Local Reviewer', userId: 'local.reviewer', providerId: 'None' };
  const command = (kind, fields) => ({ kind, sheetId: inventory, ...fields });
  const add = (cell, text, parentId) => command('sheet.addThreadedComment', { cell, text, ...(parentId === undefined ? {} : {parentId}), author, createdAt: fixedTime });
  const status = done => command('sheet.setThreadedCommentDone', { commentId: root, done });
  const setNote = (cell, text) => command('sheet.setComment', { cell, author: 'Mira Lee', text: { kind: 'plain', text } });
  assert.throws(() => source.apply(add('B4', 'Cannot replace original note')), /legacy note/u);
  assert.throws(() => source.apply(setNote('B8', 'Cannot overwrite the thread placeholder')), /different type/u);
  assert.throws(() => source.apply(add('C6', 'Wrong cell reply', root)), /parent was not found/u);
  const edits = [
    source.apply(setNote('B4', 'Supplier note updated by review')),
    source.apply(add('C6', 'Open a second comment')),
    source.apply(add('B8', 'Follow up in the opening order thread', root)),
    source.apply(status(true)),
  ];
  assert.ok(edits.every(edit => edit.changed && edit.changedNodeIds[0].includes(':review:') && edit.structuralChanges[0].kind === 'property'));
  const sameStatus = source.apply(status(true));
  assert.equal(sameStatus.changed, false);
  assert.throws(() => source.apply(add('B8', 'No reply while closed', root)), /Reopen/u);
  assert.equal(source.undo(), true);
  assert.equal(conversation(source).done, false);
  assert.equal(source.redo(), true);
  assert.equal(conversation(source).done, true);
  const outputBytes = source.save();
  const reopened = open(path, outputBytes);
  const after = worksheet(reopened);
  const relevant = readFileSync(path);
  const zipSource = unzipSync(relevant);
  const zipSaved = unzipSync(outputBytes);
  const xml = part => Buffer.from(zipSaved[part]).toString();

  test('XLSX-P168 XLSX-P169 XLSX-P170 XLSX-P287 reads authored review coordinates, person records, and VML note anchors', () => {
    const originalNote = original.comments.find(item => item.reference === 'B4');
    assert.deepEqual(originalNote.presentation.anchor, {
      from: { column: 2, columnOffset: 15, row: 3, rowOffset: 2 },
      to: { column: 5, columnOffset: 31, row: 7, rowOffset: 1 },
    });
    assert.equal(note(reopened).reference, 'B4');
    assert.deepEqual(note(reopened).presentation, originalNote.presentation);
    const messages = conversation(reopened).messages;
    assert.deepEqual(messages.slice(0,3).map(message => [message.author.displayName, message.author.userId, message.parentId]), [
      ['Mira Lee', 'mira.lee', undefined], ['Jon Yu', 'jon.yu', root], ['Ada Ng', 'ada.ng', dispatch],
    ]);
    const vml = Object.keys(zipSource).find(part => part.endsWith('.vml') && Buffer.from(zipSource[part]).toString().includes('2, 15, 3, 2, 5, 31, 7, 1'));
    assert.ok(vml);
    assert.match(xml(vml), /<x:Anchor>2, 15, 3, 2, 5, 31, 7, 1<\/x:Anchor>/u);
  });

  test('XLSX-E280 edits the source legacy note while preserving author, anchor, and the other worksheet note', () => {
    const originalNote = original.comments.find(item => item.reference === 'B4');
    assert.equal(originalNote.text.text, 'Original supplier note');
    assert.equal(note(reopened).author.name, 'Mira Lee');
    assert.equal(note(reopened).text.text, 'Supplier note updated by review');
    assert.deepEqual(note(reopened).presentation, originalNote.presentation);
    const delivery = worksheet(reopened, deliveries);
    assert.equal(delivery.comments[0].text.text, 'Delivery cutoff stays at noon');
    assert.deepEqual(zipSaved[delivery.commentsPartPath], zipSource[delivery.commentsPartPath]);
  });
  test('XLSX-E281 creates a separate threaded comment and persists the person and fallback links', () => {
    const record = conversation(reopened, 'C6');
    assert.equal(record.messages.length, 1);
    const comment = record.messages[0];
    assert.equal(comment.text, 'Open a second comment');
    assert.equal(comment.author.displayName, author.displayName);
    const fallback = note(reopened, 'C6');
    assert.equal(fallback.guid, comment.id);
    assert.equal(fallback.author.name, 'tc=' + comment.id);
    assert.ok(xml(after.commentsPartPath).includes('tc=' + comment.id));
    assert.ok(xml(comment.author.partPath).includes('userId="local.reviewer"'));
    const book = reopened.readWorkbookView({ view: 'workbench' }).workbook;
    assert.deepEqual(book.sheets[0].review.classicComments.map(note => note.ref), ['B4']);
  });
  test('XLSX-E282 writes a reply to exactly the selected thread and preserves the authored chain', () => {
    const record = conversation(reopened);
    const [top, first, nested, reply] = record.messages;
    assert.equal(top.id, root);
    assert.equal(first.id, dispatch);
    assert.equal(first.parentId, top.id);
    assert.equal(nested.parentId, first.id);
    assert.equal(nested.reference, undefined);
    assert.equal(reply.parentId, top.id);
    assert.deepEqual([top, first, nested, reply].map(item => item.author.displayName), ['Mira Lee', 'Jon Yu', 'Ada Ng', 'Local Reviewer']);
    assert.ok(xml(top.partPath).includes('parentId="' + top.id + '"'));
    assert.ok(xml(top.partPath).includes('parentId="' + first.id + '"'));
  });
  test('XLSX-E283 persists explicit done status on the root while all original messages survive', () => {
    const record = conversation(reopened);
    assert.equal(record.done, true);
    assert.equal(record.messages.length, 4);
    assert.equal(record.messages[0].done, true);
    assert.ok(record.messages.slice(1).every(item => !item.done));
    const source = xml(record.messages[0].partPath);
    const attributes = source.match(/<threadedComment [^>]* done="1"[^>]*>/gu);
    assert.equal(attributes.length, 1);
    assert.ok(attributes[0].includes(root));
    assert.ok(reopened.apply(status(false)).changed);
    assert.equal(conversation(open(path, reopened.save())).done, false);
  });
  test('XLSX-E284 exposes the original and edited native references in worksheet order', () => {
    const sheets = source.readWorkbookView({ view: 'workbench' }).workbook.sheets;
    assert.deepEqual(sheets.map(item => [item.name, item.review.classicComments.map(note => note.ref), item.review.conversations.map(thread => thread.reference)]),
      [['Inventory', ['B4'], ['B8', 'C6']], ['Deliveries', ['D7'], []]]);
  });
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'native-' + xlsxReviewFixture), outputBytes);
}
