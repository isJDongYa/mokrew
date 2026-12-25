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
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';

// Start at a known cursor position, then keep the foreground until the reader
// has measured both lines. A returning shell may repaint or scroll the screen.
export function terminalWidthFixture(cwd, mixed, latin) {
  const file = 'width.cjs';
  const rows = [mixed + '|', latin + '|'];
  const done = 'measured-' + latin;
  // Avoid scrolling the first row off a two-line terminal.
  const frame = '\x1b[2J\x1b[H' + rows.join('\r\n');
  writeFileSync(join(cwd, file), [
    "process.stdin.once('data', () => {",
    '  process.stdout.write(' + JSON.stringify('\r\n' + done + '\r\n') + ', () => process.exit(0));',
    '});',
    'process.stdout.write(' + JSON.stringify(frame) + ');',
    '',
  ].join('\n'));
  return { file, rows, done };
}
