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
// Link from the selected component, browser and process roots. A shared library
// can opt into publishing only the exports its installed clients actually use.
export function runtimeModules(packages, browser) {
  const resolved = new Map();
  const pending = [];
  function include(name, path) {
    const installed = resolved.get(name);
    if (!installed || !packages.get(name).imports.has(path)) throw new Error('运行入口缺失 ' + name + ' ' + path);
    if (installed.entries.has(path)) return;
    installed.entries.add(path);
    pending.push([name, path]);
  }
  function expose(name, key) {
    const source = packages.get(name)?.manifest;
    const entry = source?.exports?.[key]?.default;
    if (!entry || source.mokrew?.developmentExports?.includes(key)) throw new Error('引用了非运行入口 ' + name + ' ' + key);
    include(name, entry.replace(/^\.\//u, ''));
    resolved.get(name).metadata.exports[key] = { default: entry };
  }
  for (const [name, { manifest, part }] of packages) {
    const { version, type, license, author, repository, dependencies, mokrew = {} } = manifest;
    const metadata = { name, version, type, license, author, repository, private: true, dependencies, exports: {} };
    if (mokrew.document) metadata.mokrew = { document: mokrew.document };
    resolved.set(name, { entries: new Set(), metadata });
    const development = new Set(mokrew.developmentExports ?? []);
    for (const key of development) {
      if (!manifest.exports?.[key]?.default || key === '.') throw new Error('开发入口声明无效 ' + name + ' ' + key);
    }
    for (const [key, entry] of Object.entries(manifest.exports ?? {})) {
      if (!entry.default || development.has(key) || mokrew.linkedExports) continue;
      if (!browser && mokrew.browserDirectory && entry.default.startsWith('./' + mokrew.browserDirectory + '/')) continue;
      expose(name, key);
    }
    function component(node) {
      include(name, node.entry.replace(/^\.\//u, ''));
      for (const entry of node.browser?.entries ?? []) include(name, entry);
      for (const child of node.children ?? []) component(child.declaration);
    }
    if (part) component(part.declaration);
    for (const file of mokrew.processEntries ?? []) include(name, file);
  }
  for (const [name, path] of pending) {
    for (const edge of packages.get(name).imports.get(path)) {
      if (typeof edge === 'string') include(name, edge);
      else expose(edge.dependency, edge.key);
    }
  }
  for (const [name, { manifest }] of packages) {
    for (const key of manifest.mokrew?.developmentExports ?? []) {
      if (resolved.get(name).entries.has(manifest.exports[key].default.replace(/^\.\//u, ''))) {
        throw new Error('运行模块依赖开发入口 ' + name + ' ' + key);
      }
    }
  }
  return resolved;
}
