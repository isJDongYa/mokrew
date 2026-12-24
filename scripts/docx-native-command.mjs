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
import { statSync } from 'node:fs';
import { join } from 'node:path';

// Wait for the active document to own a stable Cocoa menu. An AX press
// can succeed even when the application rejects an obsolete menu version.
export async function nativeWordCommands({ evaluate, until, savedChecklistSamples }) {
  const path = join(savedChecklistSamples, 'menu-items.json');
  await evaluate('window.wordMenuReceipts=[];window.mokrew.onWordMenu((_token,version,index)=>window.wordMenuReceipts.push([version,index]));true');
  const receipts = () => evaluate('window.wordMenuReceipts');
  const stamp = () => statSync(path, { throwIfNoEntry: false })?.mtimeMs;
  async function ready(stage, matches) {
    let generation, stableSince;
    await until(async () => {
      const current = stamp();
      if (current === undefined || current !== generation || !matches() ||
          !await evaluate('document.hasFocus()&&document.fonts.status==="loaded"&&!document.querySelector("dialog[open]")')) {
        generation = current;
        stableSince = performance.now();
        return false;
      }
      return generation === stamp() && performance.now() - stableSince >= 200;
    }, stage + ' stable foreground menu');
  }
  async function press(send, ...args) {
    const count = (await receipts()).length;
    const before = stamp();
    await send(...args);
    const sent = stamp();
    try {
      await until(async () => (await receipts()).length === count + 1, 'native command received ' + (args[1] ?? args[0]));
      return receipts();
    } catch (error) {
      const focused = await evaluate('document.hasFocus()');
      console.error('Native menu delivery', { before, sent, latest: stamp(), focused, count, receipts: await receipts() });
      throw error;
    }
  }
  return { ready, press, receipts };
}
