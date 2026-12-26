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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import { parseJson, type JsonValue } from '@mokrew/contracts/json-values';
import { choice, flag, isObject, list, optional, shape, strings, text, valuesOf } from '@mokrew/contracts/response-checks';
import { createHash } from 'node:crypto';
import { readFileSync, realpathSync } from 'node:fs';
import { isAbsolute, join, relative, resolve, sep } from 'node:path';
import { fileURLToPath } from 'node:url';
import { digest, isDeclaration, visible } from '@mokrew/trait';
import { componentDeclaration, componentEntries, isPackageIdentity, packageEvidence } from '@mokrew/growth/manifest';
import type { PackageIdentity } from '@mokrew/growth/manifest';
import type { Declaration } from '@mokrew/trait';
import type { Access } from '@mokrew/growth/module';
import type { EntryName } from '@mokrew/contracts/entries';

export type Kind = 'sand' | 'soil' | 'seed' | 'growth';
type Package = { readonly version: string; readonly files: readonly string[]; readonly evidence: string };
type Member = { readonly kind: Kind; readonly package: string; readonly declaration: Declaration; readonly access?: readonly Access[] };
type Release = {
  readonly schema: 3;
  readonly selection: { profile: 'full' | 'headless'; browser: boolean; formats: readonly string[] };
  readonly browser: readonly string[];
  readonly version: string;
  readonly root: string;
  readonly bootstrap: readonly string[];
  readonly platforms: string[];
  readonly target?: { platform: string; arch: string };
  readonly choices: { sand: Record<string, string>; growth: Record<string, string> };
  readonly launchers: Record<string, { package: string; path: string }>;
  readonly packages: Record<string, Package>;
  readonly materials: Record<string, string>;
  readonly components: readonly Member[];
};

const isSelection = shape<Release['selection']>({ profile: choice('full', 'headless'), browser: flag, formats: strings });
const isRelease = shape<Release>({
  schema: choice(3), version: text, root: text, bootstrap: strings, platforms: strings, browser: strings,
  selection: isSelection,
  target: optional(shape({ platform: text, arch: text })), choices: shape({ sand: valuesOf(text), growth: valuesOf(text) }),
  launchers: valuesOf(shape({ package: text, path: text })),
  packages: valuesOf(shape<Package>({ version: text, files: strings, evidence: text })),
  materials: valuesOf(text),
  components: list(shape<Member>({
    kind: choice('sand', 'soil', 'seed', 'growth'), package: text, declaration: isDeclaration,
    access: optional(list(choice('storage', 'inspect', 'extensions', 'peers'))),
  })),
});

export const installDirectory = fileURLToPath(new URL('../../../../', import.meta.url));
const hash = (content: Buffer) => createHash('sha256').update(content).digest('hex');
const scoped = /^@mokrew\/[a-z][a-z\d.-]*$/u;
const checksum = /^[a-f0-9]{64}$/u;

function installedIdentity(base: string) {
  const metadata: unknown = JSON.parse(readFileSync(join(base, 'package.json'), 'utf8'));
  if (!isPackageIdentity(metadata)) throw new Error('mokrew 启动声明无效');
  const { name, version } = metadata;
  if (name !== 'mokrew' || typeof version !== 'string' || !/^\d+\.\d+\.\d+$/u.test(version)) throw new Error('mokrew 启动声明无效');
  const development = 'development' in metadata ? metadata.development : undefined;
  if (development !== undefined && (typeof development !== 'string' || !development.startsWith(version + '-dev.')
    || !/^\d+\.\d+\.\d+-dev\.[1-9]\d*\.[0-9a-f]{12}$/u.test(development))) {
    throw new Error('Mokrew 开发版本标识无效');
  }
  return { version, display: development ?? version };
}

export function installedVersion(base = installDirectory): string {
  return installedIdentity(base).display;
}

function material(base: string, path: string): string {
  if (!path || isAbsolute(path) || path.split(/[\\/]/u).some(part => part === '..' || part === '.')) {
    throw new Error('发行材料路径无效 ' + path);
  }
  const full = resolve(base, path);
  let located: string;
  try { located = realpathSync.native(full) }
  catch (error) { throw new Error('找不到发行材料 ' + path, { cause: error }) }
  const within = relative(base, located);
  if (within === '..' || within.startsWith('..' + sep) || isAbsolute(within)) throw new Error('发行材料路径越界 ' + path);
  return full;
}

export function installation(directory = installDirectory) {
  // Resolve the installation root once per inspection. Every material still
  // resolves its own links and is hashed again on each subsequent use.
  const base = realpathSync.native(directory);
  const lock = readFileSync(material(base, 'tree-lock.json'));
  const evidence = hash(lock);
  if (readFileSync(material(base, 'tree-lock.sha256'), 'utf8').trim() !== evidence) throw new Error('Tree 发行清单摘要不符');
  const release: unknown = JSON.parse(lock.toString('utf8'));
  if (isObject(release) && release.schema === 3 && !isSelection(release.selection)) throw new Error('安装选择与发行材料不符');
  const identity = installedIdentity(base);
  if (!isRelease(release) || release.version !== identity.version || !release.platforms.includes(process.platform)
    || release.target && (release.target.platform !== process.platform || release.target.arch !== process.arch)
    || Number(process.versions.node.split('.')[0]) < 24) {
    throw new Error('当前环境或版本与 Tree 发行清单不符');
  }

  const verify = (path: string) => {
    const expected = release.materials[path];
    if (!expected || !checksum.test(expected)) throw new Error('发行材料摘要不符 ' + path);
    const full = material(base, path);
    const bytes = readFileSync(full);
    if (hash(bytes) !== expected) throw new Error('发行材料摘要不符 ' + path);
    return { full, bytes };
  };
  const documents = new Map<string, JsonValue>();
  for (const path of Object.keys(release.materials)) {
    const { bytes } = verify(path);
    if (/^node_modules\/@mokrew\/[^/]+\/(?:package|growth|soil|sand|seed)\.json$/u.test(path)) {
      documents.set(path, parseJson(bytes.toString('utf8')));
    }
  }

  const rootOf = (name: string) => 'node_modules/' + name + '/';
  const manifests = new Map<string, PackageIdentity>();
  for (const [name, item] of Object.entries(release.packages)) {
    if (!scoped.test(name) || !item.files.includes('package.json')
      || new Set(item.files).size !== item.files.length
      || item.files.some(file => !Object.hasOwn(release.materials, rootOf(name) + file))) {
      throw new Error('组件包材料不完整 ' + name);
    }
    if (packageEvidence(item.files.map(file => {
      const hash = release.materials[rootOf(name) + file];
      if (!hash) throw new Error('组件包材料不完整 ' + name);
      return [file, hash];
    })) !== item.evidence) {
      throw new Error('组件包摘要不符 ' + name);
    }
    const metadata = documents.get(rootOf(name) + 'package.json');
    if (!isPackageIdentity(metadata)) throw new Error('组件包身份不符 ' + name);
    manifests.set(name, metadata);
    if (metadata.name !== name || metadata.version !== item.version) throw new Error('组件包身份不符 ' + name);
    for (const [dependency, version] of Object.entries(metadata.dependencies ?? {})) {
      if (scoped.test(dependency) && release.packages[dependency]?.version !== version) throw new Error('组件包依赖不符 ' + name + ' ' + dependency);
    }
  }

  const ids = new Set<string>();
  const names = new Set<string>();
  if (release.components.filter((part: Member) => part.kind === 'growth' && part.declaration.id === release.root).length !== 1) {
    throw new Error('Tree 必须锁定唯一的首个 Growth');
  }
  const components = release.components.map(part => {
    const item = release.packages[part.package];
    const { declaration, kind } = part;
    if (!['seed', 'soil', 'sand', 'growth'].includes(kind) || !item || names.has(part.package)) throw new Error('发行组件包无效 ' + part.package);
    names.add(part.package);
    const manifest = manifests.get(part.package);
    if (!manifest) throw new Error('组件清单不存在 ' + part.package);
    componentDeclaration(manifest, declaration);
    if (ids.has(declaration.id) || declaration.version !== item.version
      || !/^\.\/dist\/[a-z\d_./-]+\.js$/iu.test(declaration.entry)
      || !item.files.includes(declaration.entry.slice(2))) {
      throw new Error('组件入口未锁定或身份重复 ' + declaration.id);
    }
    ids.add(declaration.id);
    const descriptor = kind + '.json';
    const declared = documents.get(rootOf(part.package) + descriptor);
    if (!item.files.includes(descriptor) || !isDeclaration(declared) || digest(declared) !== digest(declaration)) throw new Error('组件声明与制品不符 ' + declaration.id);
    const { plan, entries, resources } = componentEntries(declaration, kind, item.files);
    const moduleRoots = new Map<string, string>();
    for (const { declaration: child } of plan) {
      if (!child.browser?.clientOnly) continue;
      const directory = child.entry.slice(2, -'index.js'.length);
      if ([...entries].some(entry => entry !== child.entry && entry.startsWith('./' + directory))) {
        throw new Error('浏览器子项不能包含其他运行入口 ' + child.id);
      }
      moduleRoots.set(child.entry, directory);
    }
    const access = part.access ?? [];
    if (!isList(access) || new Set(access).size !== access.length
      || access.some(role => !['storage', 'inspect', 'peers', 'extensions'].includes(role))
      || access.filter(role => role !== 'storage').length > 1
      || access.length && (kind !== 'growth' || declaration.id === release.root)) throw new Error('组件运行权限无效');
    return {
      ...part, access, plan, moduleRoots, license: manifests.get(part.package)?.license, format: manifests.get(part.package)?.mokrew?.document?.format, declaration: { ...declaration, evidence: item.evidence },
      readScript(entry: string, file: string): Uint8Array | undefined {
        const root = moduleRoots.get(entry);
        if (!root || typeof file !== 'string' || !/^(?:[\w-]+\/)*[\w.-]+\.js$/u.test(file)) return;
        const path = rootOf(part.package) + root + file;
        if (scripts.has(path)) return verify(path).bytes;
        return undefined;
      },
      entry(requested = declaration.entry): string {
        if (moduleRoots.has(requested)) throw new Error('客户端脚本不能作为运行端入口');
        if (!entries.has(requested)) throw new Error('未登记的组件入口');
        for (const file of item.files) verify(rootOf(part.package) + file);
        return material(base, rootOf(part.package) + requested.slice(2));
      },
      readResource(file: string): Uint8Array {
        if (!resources.has(file)) throw new Error('未登记的组件材料');
        return verify(rootOf(part.package) + file).bytes;
      },
    };
  });
  if (new Set(release.browser).size !== release.browser.length) throw new Error('浏览器材料清单无效');
  const { selection } = release;
  const installedFormats = new Set<string>();
  for (const part of components) {
    const document = manifests.get(part.package)?.mokrew?.document;
    if (!document) continue;
    if (part.kind !== 'growth' || !/^[a-z][a-z0-9]+$/u.test(document.format)
      || !part.declaration.provides.some(item => item.id === 'mokrew.document.engine.' + document.format)) {
      throw new Error('文档组件与声明不符 ' + part.package);
    }
    installedFormats.add(document.format);
  }
  if (!selection || !['full', 'headless'].includes(selection.profile)
    || selection.browser !== (selection.profile === 'full') || selection.browser !== !!release.browser.length
    || new Set(selection.formats).size !== selection.formats.length
    || selection.formats.length !== installedFormats.size || selection.formats.some(name => !installedFormats.has(name))) {
    throw new Error('安装选择与发行材料不符');
  }
  const browser = new Set(release.browser);
  const scripts = new Set<string>();
  for (const part of components) for (const [entry, root] of part.moduleRoots) {
    const prefix = rootOf(part.package);
    if (part.kind !== 'growth' || !selection.browser || !browser.has(prefix + entry.slice(2))) {
      throw new Error('浏览器子项入口未发布 ' + part.package);
    }
    for (const file of browser) if (file.startsWith(prefix + root) && file.endsWith('.js')) scripts.add(file);
  }
  for (const file of browser) {
    const member = /^node_modules\/(@mokrew\/[a-z][a-z\d.-]*)\/(.+)$/u.exec(file);
    if (!member || !Object.hasOwn(release.materials, file)) throw new Error('浏览器材料未锁定 ' + file);
    if (scripts.has(file)) continue;
    const [, name, entry] = member;
    if (!name || !entry) throw new Error('浏览器材料未锁定 ' + file);
    const part = components.find(item => item.package === name);
    const ui = part?.declaration.browser;
    const allowed = entry.startsWith('assets/')
      ? ui?.assets.some(prefix => entry === prefix || prefix.endsWith('/') && entry.startsWith(prefix))
      : entry.endsWith('.js') && (part ? !!ui && entry.startsWith('dist/ui/') : entry.startsWith('dist/'));
    if (!allowed) throw new Error('浏览器材料越过公开边界 ' + file);
  }
  for (const part of components) {
    const ui = part.declaration.browser;
    if (!ui) continue;
    if (part.kind !== 'growth' || !ui.entries.length
      || ui.entries.some(entry => !browser.has(rootOf(part.package) + entry) || scripts.has(rootOf(part.package) + entry))
      || ui.assets.some(prefix => !prefix.startsWith('assets/') || ![...browser].some(file =>
        file === rootOf(part.package) + prefix || prefix.endsWith('/') && file.startsWith(rootOf(part.package) + prefix)))) {
      throw new Error('浏览器入口或材料未发布 ' + part.package);
    }
  }
  const roots = components.filter(part => part.kind === 'growth' && part.declaration.id === release.root);
  if (roots.length !== 1) throw new Error('Tree 必须锁定唯一的首个 Growth');
  const one = (kind: 'soil' | 'seed') => {
    const items = components.filter(part => part.kind === kind);
    if (items.length !== 1) throw new Error('Tree 必须锁定唯一的 ' + kind + ' 包');
    return itemAt(items, 0);
  };
  for (const kind of ['sand', 'growth'] as const) {
    const choices = release.choices[kind];
    if (!choices || typeof choices !== 'object' || Array.isArray(choices)) throw new Error('发行材料选配规则无效');
    for (const [id, provider] of Object.entries(choices)) {
      const selected = components.filter(part => part.kind === kind).flatMap(part => part.plan).find(slot => slot.position === provider);
      if (!selected?.declaration.provides.some(contract => contract.id === id && contract.operations.some(operation =>
        visible(undefined, selected, { ...contract, operations: [operation] })))) throw new Error('发行材料选配规则不存在或不兼容 ' + id);
    }
  }
  return {
    directory, version: identity.display, evidence, choices: release.choices, components,
    bootstrap: [release.root, ...release.bootstrap],
    root: itemAt(roots, 0), seed: one('seed'), soil: one('soil'),
    legalMaterial(path: string): string {
      if (!['LICENSE','LICENSE.zh-CN','NOTICE'].includes(path) && !path.startsWith('LICENSES/')) throw new Error('许可材料路径无效');
      return verify(path).full;
    },
    browserMaterial(path: string): string | undefined { return browser.has(path) && !scripts.has(path) ? verify(path).full : undefined },
    launcher(name: Exclude<EntryName, 'web'>): string {
      const selected = release.launchers[name];
      if (!selected || !components.some(part => part.kind === 'growth' && part.package === selected.package)
        || !release.packages[selected.package]?.files.includes(selected.path)) throw new Error('平台入口未锁定 ' + name);
      return verify(rootOf(selected.package) + selected.path).full;
    },
  };
}
