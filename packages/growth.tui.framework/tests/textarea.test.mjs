import test from 'node:test';
import assert from 'node:assert/strict';
import {
  Buffer,
  Textarea,
  TextareaModel,
  rect,
  style,
} from '../dist/index.js';

test('textarea model edits multiple lines and reports cursor position', () => {
  const model = new TextareaModel({ value: 'Hello\nWorld' });

  model.moveToStart();
  model.insert('Say ');
  model.moveToEnd();
  model.newline();
  model.insert('!');

  assert.equal(model.value, 'Say Hello\nWorld\n!');
  assert.deepEqual(model.cursorPoint(), { row: 2, column: 1 });
});

test('textarea handles key events for text editing and submit', () => {
  const model = new TextareaModel({ value: 'a' });

  assert.equal(model.handleKey({ kind: 'key', name: 'b', text: 'b' }), 'handled');
  assert.equal(model.handleKey({ kind: 'key', name: 'enter' }), 'newline');
  assert.equal(model.handleKey({ kind: 'key', name: 'enter', alt: true }), 'submit');
  assert.equal(model.value, 'ab\n');
});

test('textarea widget renders placeholder, value, and cursor style', () => {
  const emptyBuffer = Buffer.empty(10, 2);
  new Textarea(new TextareaModel({ placeholder: 'Type...' }), {
    placeholderStyle: style({ dim: true }),
  }).render(emptyBuffer, rect(0, 0, 10, 2));

  assert.equal(emptyBuffer.toPlainTextLines()[0], 'Type...   ');
  assert.equal(emptyBuffer.cellAt(0, 0).style.dim, true);

  const valueBuffer = Buffer.empty(10, 2);
  new Textarea(new TextareaModel({ value: 'Hi', cursor: 1 }), {
    cursorStyle: style({ inverse: true }),
  }).render(valueBuffer, rect(0, 0, 10, 2));

  assert.equal(valueBuffer.toPlainTextLines()[0], 'Hi        ');
  assert.equal(valueBuffer.cellAt(1, 0).style.inverse, true);
});
