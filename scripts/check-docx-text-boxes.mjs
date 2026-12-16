import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { createDocxDocumentSession as open } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';

const name = 'docx-71-spillway-textbox-dispatch.docx';
const input = readFileSync(join(resolve(process.argv[2] ?? '../../test_echo_code/test1'),
  '__echoink_document_fixtures__', 'docx', name));
const output = process.argv[3] && resolve(process.argv[3]);
const source = () => open(name, input);
const boxes = session => session.ast().word.blocks.flatMap(block =>
  (block.runs ?? []).map(run => run.image).filter(image => image?.box));
const byName = (session, title) => boxes(session).find(box => box.name === title);
const body = session => Buffer.from(session.readPart('word/document.xml')).toString();

test('DOCX-P248 reads a linked native text-box story and continuation sequence', () => {
  const session = source();
  const [first, continuation] = boxes(session);
  assert.deepEqual([first.box.story, first.box.sequence, continuation.box.story, continuation.box.sequence], [7, 0, 7, 1]);
  assert.equal(first.box.paragraphs.length, 5);
  assert.equal(first.box.paragraphs[0].runs[0].color, '#356567');
  assert.equal(continuation.box.continuation, true);
  assert.equal(continuation.box.paragraphs.length, 0);
  assert.deepEqual(session.serialize(), input);
});

test('DOCX-P249 reads actual box padding and rotated writing direction', () => {
  const session = source();
  const [first, , last] = boxes(session);
  assert.deepEqual(first.box.insets, { left: 15, right: 6, top: 5, bottom: 3 });
  assert.equal(last.box.direction, 'vert270');
  assert.equal(last.box.insets.left, 8);
  assert.deepEqual([first.width, first.height], [252, 55]);
});

function add(session, title, text) {
  const command = { kind: 'word.insertTextBox', name: title, text, width: 172, height: 45 };
  assert.ok(session.apply(command).changed);
  return byName(session, title).drawingId;
}

test('DOCX-E178 inserts and edits native WordprocessingDrawing text boxes', () => {
  const session = source();
  const drawingId = add(session, 'Receiver note', 'Initial release');
  assert.ok(session.apply({ kind: 'word.setTextBoxText', drawingId, text: 'Flow verified\nLog transferred' }).changed);
  const reopened = open(name, session.serialize());
  assert.deepEqual(byName(reopened, 'Receiver note').box.paragraphs.map(paragraph => paragraph.text),
    ['Flow verified', 'Log transferred']);
  assert.match(body(reopened), /name="Receiver note".*?<[\w.-]+:txbx><w:txbxContent>[\s\S]*?Flow verified/u);
  assert.deepEqual(reopened.readPart('word/styles.xml'), source().readPart('word/styles.xml'));
  assert.equal(session.state().legacyFallbackCount, 0);
});
test('DOCX-E179 links two text boxes without duplicating or discarding story text', () => {
  const session = source();
  const sourceDrawingId = add(session, 'Start one', 'First entry\nSecond entry\nThird entry');
  const targetDrawingId = add(session, 'Continue one', '');
  assert.ok(session.apply({ kind: 'word.linkTextBoxes', drawingId: sourceDrawingId, targetDrawingId }).changed);
  const serialized = session.serialize();
  const reopened = open(name, serialized);
  const start = byName(reopened, 'Start one').box;
  const follow = byName(reopened, 'Continue one').box;
  assert.ok(Number.isSafeInteger(start.story) && start.story !== 7);
  assert.equal(start.story, follow.story);
  assert.equal(follow.sequence, 1);
  assert.deepEqual(start.paragraphs.map(paragraph => paragraph.text), ['First entry', 'Second entry', 'Third entry']);
  assert.equal(follow.paragraphs.length, 0);
  assert.equal((body(reopened).match(/Third entry/gu) ?? []).length, 1);
  assert.ok(session.undo());
  assert.equal(byName(session, 'Continue one').box.continuation, false);
  assert.ok(session.redo());
  assert.deepEqual(session.serialize(), serialized);
  if (output) {
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, 'docx-71-textboxes-linked.docx'), serialized);
  }
});
