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
import { buildSync } from 'esbuild';

function* views(declaration) {
  if (declaration.browser) yield declaration.browser;
  for (const child of declaration.children ?? []) yield* views(child.declaration);
}

/** Resolve emitted ESM, including literal import() edges, against the staged installation. */
export function browserMaterials(stage, lock) {
  const files = new Set();
  const entries = [];
  for (const part of lock.components) for (const browser of views(part.declaration)) {
    const root = 'node_modules/' + part.package + '/';
    for (const entry of browser.entries) {
      if (!/^dist\/ui\/[\w./-]+\.js$/u.test(entry) || !lock.packages[part.package].files.includes(entry)) {
        throw new Error('浏览器入口未锁定 ' + entry);
      }
      entries.push(root + entry);
    }
    for (const file of lock.packages[part.package].files) {
      if (browser.assets.some(prefix => file === prefix || prefix.endsWith('/') && file.startsWith(prefix))) {
        if (!file.startsWith('assets/')) throw new Error('组件公开材料路径越界 ' + file);
        files.add(root + file);
      }
    }
  }
  if (entries.length) {
    const { metafile } = buildSync({ absWorkingDir: stage, entryPoints: entries,
      bundle: true, platform: 'browser', format: 'esm', outdir: 'browser-graph', write: false, metafile: true });
    for (const file of Object.keys(metafile.inputs)) {
      const path = file.replaceAll('\\', '/');
      const match = /^node_modules\/(@mokrew\/[\w.-]+)\/(dist\/.+\.js)$/u.exec(path);
      if (!match || !lock.packages[match[1]]?.files.includes(match[2])) throw new Error('浏览器依赖未锁定 ' + path);
      files.add(path);
    }
  }
  return [...files].sort();
}

// Only map named exports in the active browser dependency graph. Some
// exports and their emitted filenames differ, so map specifiers exactly.
export function browserImportMap(materials, modules, components) {
  const files = new Set(materials);
  const imports = {};
  for (const [name, {metadata}] of modules) {
    if (components.some(part => part.package === name)) continue;
    for (const [key, entry] of Object.entries(metadata.exports)) {
      const file = entry.default.slice(2);
      if (!files.has('node_modules/' + name + '/' + file)) continue;
      const specifier = name + key.slice(1);
      if (!/^@mokrew\/[\w.-]+(?:\/[\w.-]+)*$/u.test(specifier) || !/^dist\/[\w./-]+\.js$/u.test(file))
        throw new Error('无效的浏览器导入 ' + specifier);
      imports[specifier] = '/_pkg/' + name.slice('@mokrew/'.length) + '/' + file;
    }
  }
  return { imports };
}
