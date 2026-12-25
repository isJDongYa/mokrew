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
import { existsSync } from 'node:fs';
import { rename } from 'node:fs/promises';
import { basename, join } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';

// Windows can retain handles briefly after Electron exits. Keep each move
// atomic, including moves back to the staging area during rollback.
export async function movePackage(from, to, { platform = process.platform, move = rename, sleep = delay } = {}) {
  for (let attempt = 0; ; attempt++) {
    try {
      await move(from, to);
      return;
    } catch (error) {
      if (platform !== 'win32' || !['EPERM', 'EACCES', 'EBUSY'].includes(error.code) || attempt >= 10) throw error;
      await sleep(100 * (attempt + 1));
    }
  }
}

export class PackageRestoreError extends AggregateError {}

export async function publishPackages(stage, output, products, setup) {
  const moved = [];
  try {
    for (const product of products) {
      const result = join(output, basename(product));
      const previous = join(stage, 'previous-' + basename(product));
      if (existsSync(result)) await movePackage(result, previous);
      const move = { product, result, previous, published: false };
      moved.push(move);
      await movePackage(product, result);
      move.published = true;
    }
    await setup?.();
  } catch (error) {
    try {
      for (const { product, result, previous, published } of moved.reverse()) {
        if (published) await movePackage(result, product);
        if (existsSync(previous)) await movePackage(previous, result);
      }
    } catch (restoreError) {
      throw new PackageRestoreError([error, restoreError], '请从此目录恢复旧包 ' + stage);
    }
    throw error;
  }
  for (const { result } of moved) console.log(result);
}
