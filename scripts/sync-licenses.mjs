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
import { existsSync, lstatSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { isDeepStrictEqual } from 'node:util';
import { declaration, languages, license, local, metadata, notice, packages, packageNotices, policy, root, text, validatePolicy } from './license-policy.mjs';
import { sourceHeaders } from './license-headers.mjs';

// Only classify packages explicitly listed by the owner. Never rewrite an arbitrary Growth.
export function synchronize(write = false) {
  validatePolicy();
  const lockPath = join(root, 'package-lock.json');
  const lock = JSON.parse(text(lockPath));
  const changes = [];
  function compare(file, expected) {
    if (existsSync(file) && !lstatSync(file).isFile()) throw new Error('许可文件必须是普通文件 ' + file);
    if (existsSync(file) && text(file).replaceAll('\r\n', '\n') === expected.replaceAll('\r\n', '\n')) return;
    changes.push(local(file));
    if (write) writeFileSync(file, expected);
  }
  for (const { directory, manifest } of packages()) {
    const name = manifest.name;
    const entry = lock.packages[local(directory)];
    if (!entry) throw new Error('锁文件缺少包 ' + name);
    if (Object.hasOwn(policy.exceptions, name)) {
      if (manifest.license !== policy.exceptions[name] || entry.license !== manifest.license) throw new Error('另行许可不匹配 ' + name);
      for (const file of packageNotices(name)) if (!text(join(directory,file)).trim()) throw new Error('缺少原始声明 ' + name);
      continue;
    }
    if (manifest.license && manifest.license !== license || entry.license && entry.license !== license)
      throw new Error('请先核实旧许可 ' + name);
    for (const file of languages) compare(join(directory,file), text(join(root,file)));
    compare(join(directory,'NOTICE'), notice(manifest, directory));
    const desired = declaration(name,directory);
    const missing = manifest.files && packageNotices(name).filter(file => !manifest.files.includes(file));
    if (!isDeepStrictEqual(metadata(manifest), desired) || missing?.length) {
      const path = join(directory,'package.json');
      const original = text(path);
      // Preserve the project's compact nested declarations on the first sync.
      if (![manifest.license,manifest.author,manifest.repository].some(Boolean)) {
        const fields = JSON.stringify(desired,null,2).slice(2,-2);
        let revised = original.replace(/^  "private": true,/mu, match => match + '\n' + fields + ',');
        if (missing?.length) revised = revised.replace(/"files": \[/u, match => match + missing.map(n => '\n    "' + n + '",').join(''));
        if (!isDeepStrictEqual(metadata(JSON.parse(revised)),desired)) throw new Error('清单格式异常 ' + name);
        compare(path,revised);
      } else {
        Object.assign(manifest, desired);
        if (missing?.length) manifest.files.push(...missing);
        compare(path,JSON.stringify(manifest,null,2)+'\n');
      }
    }
    entry.license = license;
  }
  compare(lockPath,JSON.stringify(lock,null,2)+'\n');
  if (!write && changes.length) throw new Error('许可不同步，请运行 npm run license:sync\n'+changes.join('\n'));
  return changes.length + sourceHeaders(write);
}
if (import.meta.main) console.log('许可同步完成，更新 ' + synchronize(true) + ' 个文件。')
