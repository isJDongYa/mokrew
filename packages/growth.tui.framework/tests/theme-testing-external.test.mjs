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
import test from 'node:test';
import assert from 'node:assert/strict';
import {
  TestFrame,
  Text,
  createExternalEditorCommand,
  createTheme,
  rect,
  resolveThemeStyle,
  styleToAnsi,
} from '../dist/index.js';

test('theme resolves semantic tokens for truecolor and low-color terminals', () => {
  const theme = createTheme({
    bgPrimary: '#101010',
    bgElevated: '#181818',
    textPrimary: '#eeeeee',
    textMuted: '#888888',
    accent: '#4da3ff',
    danger: '#ff5555',
    success: '#22aa66',
  });

  assert.deepEqual(resolveThemeStyle(theme, 'accent', { colorDepth: 24 }), { fg: '#4da3ff' });
  assert.deepEqual(resolveThemeStyle(theme, 'danger', { colorDepth: 4 }), { fg: 'red' });
});

test('style renderer emits truecolor ANSI for hex foreground and background colors', () => {
  assert.equal(
    styleToAnsi({ fg: '#f3a43b', bg: '#2f2f2f' }),
    '\x1b[38;2;243;164;59;48;2;47;47;47m',
  );
});

test('style renderer downgrades hex colors to 256 color ANSI when truecolor is unavailable', () => {
  const ansi = styleToAnsi({ fg: '#f3a43b', bg: '#2f2f2f' }, { colorDepth: 8 });

  assert.match(ansi, /^\x1b\[38;5;\d+;48;5;\d+m$/);
  assert.doesNotMatch(ansi, /38;2/);
  assert.doesNotMatch(ansi, /48;2/);
});

test('test frame captures plain text rendering', () => {
  const frame = new TestFrame(12, 3);
  frame.render(new Text('hello'), rect(2, 1, 5, 1));

  assert.deepEqual(frame.capturePlain(), [
    '            ',
    '  hello     ',
    '            ',
  ]);
});

test('external editor command keeps executable separate from arguments', () => {
  const command = createExternalEditorCommand('vim', '/tmp/a file.ts', { line: 12, column: 3 });

  assert.equal(command.file, '/tmp/a file.ts');
  assert.deepEqual(command.args, ['+/call cursor(12,3)', '/tmp/a file.ts']);
});
