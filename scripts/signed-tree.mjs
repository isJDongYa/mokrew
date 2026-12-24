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
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { lstatSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { packageEvidence } from '@mokrew/growth/manifest';
import { includeHelper } from './package-runtime.mjs';

const checksum = value => createHash('sha256').update(value).digest('hex');
const payload = lock => JSON.stringify(lock, null, 2) + '\n';

// The build was verified before signing. A signer may change the selected
// native executables, never the browser modules, declarations or installation.
export function refreshSignedTree(program, built) {
  const manifest = join(program, 'tree-lock.json');
  const stamp = join(program, 'tree-lock.sha256');
  const prior = payload(built);
  if (readFileSync(manifest, 'utf8') !== prior || readFileSync(stamp, 'utf8').trim() !== checksum(prior)) {
    throw new Error('签名过程中安装清单发生变化');
  }
  const locked = structuredClone(built);
  const prefix = 'node_modules/@mokrew/';
  const changed = new Set();
  for (const [path, before] of Object.entries(built.materials)) {
    const file = join(program, path);
    if (!lstatSync(file).isFile()) throw new Error('签名材料不是普通文件 ' + path);
    const after = checksum(readFileSync(file));
    if (after === before) continue;
    if (built.target.platform !== 'darwin' || !path.startsWith(prefix)
      || !includeHelper(path.slice(prefix.length), built.target, built.selection)) {
      throw new Error('签名过程中非原生材料发生变化 ' + path);
    }
    execFileSync('/usr/bin/codesign', ['--verify', '--strict', file]);
    locked.materials[path] = after;
    changed.add('@mokrew/' + path.slice(prefix.length).split('/')[0]);
  }
  if (!changed.size) return;
  for (const name of changed) {
    const entry = locked.packages[name];
    entry.evidence = packageEvidence(entry.files.map(file => [file, locked.materials['node_modules/' + name + '/' + file]]));
  }
  const result = payload(locked);
  writeFileSync(manifest, result);
  writeFileSync(stamp, checksum(result) + '\n');
}
