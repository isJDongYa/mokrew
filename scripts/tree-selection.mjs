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
import { dirname, join } from 'node:path';
import { rmSync, writeFileSync } from 'node:fs';
import { parseArgs } from 'node:util';

export function selectTree(source, packages, args) {
  const { values } = parseArgs({ args, options: {
    profile: { type: 'string', default: 'full' }, formats: { type: 'string' },
  } });
  const profile = source.profiles[values.profile];
  if (!Object.hasOwn(source.profiles, values.profile)) throw new Error('未知安装组合 ' + values.profile);
  const formats = new Map();
  for (const name of source.components) {
    const info = packages.get(name)?.manifest.mokrew?.document;
    if (info) {
      if (!/^[a-z][a-z0-9]+$/u.test(info.format) || formats.has(info.format)) throw new Error('格式包身份冲突 ' + name);
      formats.set(info.format, name);
    }
  }
  const requested = values.formats === undefined ? [...formats.keys()] : values.formats === 'none' ? [] : values.formats.split(',');
  if (new Set(requested).size !== requested.length || requested.some(format => !formats.has(format))) throw new Error('未知或重复的安装格式');
  const omit = new Set(profile.omit);
  for (const [format, name] of formats) if (!requested.includes(format)) omit.add(name);
  const components = source.components.filter(name => !omit.has(name));
  const launchers = Object.fromEntries(Object.entries(source.launchers).filter(([, entry]) =>
    components.includes(entry.split('/').slice(0, 2).join('/'))));
  const variant = [values.profile === 'full' ? '' : values.profile,
    values.formats === undefined ? '' : requested.slice().sort().join('-') || 'none'].filter(Boolean);
  return { ...source, components, launchers, output: ['tree', ...variant].join('-'),
    selection: { profile: values.profile, browser: profile.browser, formats: requested } };
}

/** Decide membership on the staging copy. Never change an input package or its compiled output. */
export function selectedDeclaration(source, selection, manifest) {
  const browser = selection.browser && (!manifest?.mokrew?.documentWorkspace || selection.formats.length > 0);
  if (browser || !source.children) return source;
  const children = source.children.filter(child => child.when !== 'browser').map(child =>
    ({ ...child, declaration: selectedDeclaration(child.declaration, selection, manifest) }));
  return { ...source, children };
}

export function pruneOmittedModules(destination, original, selected) {
  const retained = [...selected.entries].map(entry => dirname(entry));
  for (const entry of original.entries) {
    if (selected.entries.has(entry)) continue;
    const directory = dirname(entry);
    if (directory === './dist' || retained.some(active => active === directory || active.startsWith(directory + '/'))) {
      throw new Error('被省略的组件与保留项共用入口目录 ' + directory);
    }
    rmSync(join(destination, directory), { recursive: true });
  }
  for (const file of original.resources) if (!selected.resources.has(file)) rmSync(join(destination, file));
}

export function writeSelectedDeclaration(destination, part) {
  writeFileSync(join(destination, part.kind + '.json'), JSON.stringify(part.declaration, null, 2) + '\n');
}
