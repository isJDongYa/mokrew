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
import { existsSync, readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const directories = path => readdirSync(path, { withFileTypes:true }).filter(entry => entry.isDirectory()).map(entry => entry.name);

// An owner's private libraries contain importable code only. They have no
// registration, runtime entry point or authority of their own.
export function workspacePackages(source) {
  const packages = new Map();
  function register(root, name, owner) {
    const directory = join(root, name);
    const manifest = JSON.parse(readFileSync(join(directory, 'package.json'), 'utf8'));
    if (manifest.name !== '@mokrew/' + name || packages.has(manifest.name)) throw new Error('包名与目录不符或重复 ' + name);
    if (owner && (manifest.private !== true || manifest.mokrew?.linkedExports !== true || !owner.dependencies?.[manifest.name]
      || manifest.main || manifest.bin || !Object.keys(manifest.exports ?? {}).length
      || Object.keys(manifest.exports).some(key => !key.startsWith('./'))
      || Object.keys(manifest.mokrew).some(key => key !== 'linkedExports') ||
      ['growth','seed','soil','sand'].some(kind => existsSync(join(directory, kind+'.json'))))) {
      throw new Error('私有库不得声明运行入口，且必须由所属包引用 ' + name);
    }
    packages.set(manifest.name, { manifest, directory, owner:owner?.name });
    return manifest;
  }
  for (const name of directories(source)) {
    const manifest = register(source, name);
    const libraries = join(source, name, 'libraries');
    if (!existsSync(libraries)) continue;
    for (const library of directories(libraries)) register(libraries, library, manifest);
  }
  for (const { manifest } of packages.values()) {
    for (const name of Object.keys(manifest.dependencies ?? {})) {
      const owner = packages.get(name)?.owner;
      if (owner && owner !== manifest.name) throw new Error('私有库只能由所属包引用 ' + manifest.name + ' ' + name);
    }
  }
  return packages;
}
