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
import { execFile, execFileSync } from 'node:child_process';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';

const run = promisify(execFile);
const source = name => fileURLToPath(new URL('./document-macos/' + name + '.swift', import.meta.url));

export function documentHelper({ project, desktopPid }, task) {
  assert.equal(process.platform, 'darwin');
  assert.ok(Number.isInteger(desktopPid) && desktopPid > 0);
  const helper = join(dirname(project), 'probe-' + task);
  execFileSync('swiftc', [source('access'), source(task), '-o', helper]);
  return helper;
}

export function documentProbe(ctx, task) {
  const helper = documentHelper(ctx, task);
  return (...args) => run(helper, [String(ctx.desktopPid), ...args], { encoding: 'utf8', timeout: 25000 })
    .then(result => result.stdout.trim());
}

export function printPanelProbe(ctx) {
  const observe = documentProbe(ctx, 'print-panel');
  return async (selector, expectedPages) => {
    // A native panel can suspend Chromium's mouse-release response until it is dismissed.
    const [click, observed] = await Promise.allSettled([
      ctx.mouseClick(selector),
      expectedPages === undefined ? observe() : observe(String(expectedPages)),
    ]);
    if (observed.status === 'rejected') throw observed.reason;
    if (click.status === 'rejected' && !String(click.reason).includes('Window script timed out: Input.dispatchMouseEvent')) throw click.reason;
    const panel = JSON.parse(observed.value);
    assert.equal(panel.pid, ctx.desktopPid);
    assert.ok(panel.pdf && panel.print && panel.cancelled && panel.controls.includes('PDF'), JSON.stringify(panel));
    return panel;
  };
}
