import test from 'node:test';
import assert from 'node:assert/strict';
import {
  Buffer,
  Paragraph,
  line,
  rect,
  span,
  style,
  styledText,
  wrapLine,
} from '../dist/index.js';

test('wraps styled lines without losing span styles', () => {
  const wrapped = wrapLine(line([
    span('Hello ', style({ fg: 'green' })),
    span('世界', style({ bold: true })),
    span(' from Echo'),
  ]), 10);

  assert.deepEqual(wrapped.map((entry) => entry.plainText), [
    'Hello 世界',
    ' from Echo',
  ]);
  assert.equal(wrapped[0].spans[0].style.fg, 'green');
  assert.equal(wrapped[0].spans[1].style.bold, true);
});

test('paragraph renders wrapped and aligned text', () => {
  const buffer = Buffer.empty(12, 4);

  new Paragraph('Hello world from Echo', { wrap: true }).render(buffer, rect(0, 0, 12, 3));
  new Paragraph('OK', { align: 'center' }).render(buffer, rect(0, 3, 12, 1));

  assert.deepEqual(buffer.toPlainTextLines(), [
    'Hello world ',
    'from Echo   ',
    '            ',
    '     OK     ',
  ]);
});

test('paragraph renders styled spans into the buffer', () => {
  const buffer = Buffer.empty(8, 1);

  new Paragraph(styledText([
    line([
      span('Go', style({ fg: 'cyan' })),
      span('!', style({ bold: true })),
    ]),
  ])).render(buffer, rect(0, 0, 8, 1));

  assert.equal(buffer.toPlainTextLines()[0], 'Go!     ');
  assert.equal(buffer.cellAt(0, 0).style.fg, 'cyan');
  assert.equal(buffer.cellAt(2, 0).style.bold, true);
});
