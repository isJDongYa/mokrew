import { createHash } from 'node:crypto';
import { readFileSync, realpathSync } from 'node:fs';
import { isAbsolute, join, relative, resolve, sep } from 'node:path';
import { fileURLToPath } from 'node:url';
import { digest } from '@mokrew/trait';
import { componentDeclaration, packageEvidence } from '@mokrew/growth/manifest';
import type { PackageIdentity } from '@mokrew/growth/manifest';
import type { Declaration } from '@mokrew/trait';
import type { EntryName } from '@mokrew/contracts/entries';

export type Kind = 'sand' | 'soil' | 'seed' | 'growth';
type Package = { readonly version: string; readonly files: readonly string[]; readonly evidence: string };
type Member = { readonly kind: Kind; readonly package: string; readonly declaration: Declaration };
type Release = {
  readonly schema: 2;
  readonly version: string;
  readonly root: string;
  readonly platforms: string[];
  readonly target?: { platform: string; arch: string };
  readonly choices: { sand: Record<string, string>; growth: Record<string, string> };
  readonly launchers: Record<string, { package: string; path: string }>;
  readonly packages: Record<string, Package>;
  readonly materials: Record<string, string>;
  readonly components: readonly Member[];
};

export const installDirectory = fileURLToPath(new URL('../../../../', import.meta.url));
const hash = (content: Buffer) => createHash('sha256').update(content).digest('hex');
const scoped = /^@mokrew\/[a-z][a-z\d.-]*$/u;
const checksum = /^[a-f0-9]{64}$/u;

export function installedVersion(base = installDirectory): string {
  const { name, version } = JSON.parse(readFileSync(join(base, 'package.json'), 'utf8')) as { name?: string; version?: string };
  if (name !== 'mokrew' || typeof version !== 'string' || !/^\d+\.\d+\.\d+$/u.test(version)) throw new Error('mokrew 启动声明无效');
  return version;
}
function material(base: string, path: string): string {
  if (!path || isAbsolute(path) || path.split(/[\\/]/u).some(part => part === '..' || part === '.')) {
    throw new Error('发行材料路径无效 ' + path);
  }
  const full = resolve(base, path);
  let located: string;
  try { located = realpathSync(full) }
  catch (error) { throw new Error('找不到发行材料 ' + path, { cause: error }) }
  const basePath = realpathSync(base);
  const within = relative(basePath, located);
  if (within === '..' || within.startsWith('..' + sep) || isAbsolute(within)) throw new Error('发行材料路径越界 ' + path);
  return full;
}

export function installation(base = installDirectory) {
  const lock = readFileSync(material(base, 'tree-lock.json'));
  const evidence = hash(lock);
  if (readFileSync(material(base, 'tree-lock.sha256'), 'utf8').trim() !== evidence) throw new Error('Tree 发行清单摘要不符');
  const release = JSON.parse(lock.toString('utf8')) as Release;
  if (release.schema !== 2 || release.version !== installedVersion(base)
    || !Array.isArray(release.platforms) || !release.platforms.includes(process.platform)
    || release.target && (release.target.platform !== process.platform || release.target.arch !== process.arch)
    || Number(process.versions.node.split('.')[0]) < 24
    || !Array.isArray(release.components) || !release.materials || !release.packages || !release.choices) {
    throw new Error('当前环境或版本与 Tree 发行清单不符');
  }

  const verified = new Set<string>();
  const verify = (path: string) => {
    const expected = release.materials[path];
    const full = material(base, path);
    if (!expected || !checksum.test(expected) || hash(readFileSync(full)) !== expected) throw new Error('发行材料摘要不符 ' + path);
    verified.add(path);
    return full;
  };
  for (const path of Object.keys(release.materials)) verify(path);

  const rootOf = (name: string) => 'node_modules/' + name + '/';
  const manifests = new Map<string, PackageIdentity>();
  for (const [name, item] of Object.entries(release.packages)) {
    if (!scoped.test(name) || !Array.isArray(item.files) || !item.files.includes('package.json')
      || new Set(item.files).size !== item.files.length
      || item.files.some(file => !verified.has(rootOf(name) + file))) {
      throw new Error('组件包材料不完整 ' + name);
    }
    if (packageEvidence(item.files.map(file => [file, release.materials[rootOf(name) + file]!])) !== item.evidence) {
      throw new Error('组件包摘要不符 ' + name);
    }
    const metadata = JSON.parse(readFileSync(material(base, rootOf(name) + 'package.json'), 'utf8')) as PackageIdentity;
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
  const components = (release.components as readonly Member[]).map(part => {
    const item = release.packages[part.package];
    const { declaration, kind } = part;
    if (!['seed', 'soil', 'sand', 'growth'].includes(kind) || !item || names.has(part.package)) throw new Error('发行组件包无效 ' + part.package);
    names.add(part.package);
    componentDeclaration(manifests.get(part.package)!, declaration);
    if (ids.has(declaration.id) || declaration.version !== item.version
      || !/^\.\/dist\/[a-z\d_./-]+\.js$/iu.test(declaration.entry)
      || !item.files.includes(declaration.entry.slice(2))) {
      throw new Error('组件入口未锁定或身份重复 ' + declaration.id);
    }
    ids.add(declaration.id);
    const descriptor = kind + '.json';
    const declared = JSON.parse(readFileSync(material(base, rootOf(part.package) + descriptor), 'utf8'));
    if (!item.files.includes(descriptor) || digest(declared) !== digest(declaration)) throw new Error('组件声明与制品不符 ' + declaration.id);
    return {
      ...part, declaration: { ...declaration, evidence: item.evidence },
      entry(): string {
        for (const file of item.files) verify(rootOf(part.package) + file);
        return material(base, rootOf(part.package) + declaration.entry.slice(2));
      },
    };
  });
  const roots = components.filter(part => part.kind === 'growth' && part.declaration.id === release.root);
  if (roots.length !== 1) throw new Error('Tree 必须锁定唯一的首个 Growth');
  const one = (kind: 'soil' | 'seed') => {
    const items = components.filter(part => part.kind === kind);
    if (items.length !== 1) throw new Error('Tree 必须锁定唯一的 ' + kind + ' 包');
    return items[0]!;
  };
  for (const kind of ['sand', 'growth'] as const) {
    const choices = release.choices[kind];
    if (!choices || typeof choices !== 'object' || Array.isArray(choices)) throw new Error('发行材料选配规则无效');
    for (const [id, provider] of Object.entries(choices)) {
      const selected = components.find(part => part.kind === kind && part.declaration.id === provider);
      if (!selected?.declaration.provides.some(contract => contract.id === id)) throw new Error('发行材料选配规则不存在或不兼容 ' + id);
    }
  }
  return {
    directory: base, version: release.version, evidence, choices: release.choices, components,
    root: roots[0]!, seed: one('seed'), soil: one('soil'),
    includes(path: string): boolean { return verified.has(path) },
    launcher(name: Exclude<EntryName, 'web'>): string {
      const selected = release.launchers[name];
      if (!selected || !components.some(part => part.kind === 'growth' && part.package === selected.package)
        || !release.packages[selected.package]?.files.includes(selected.path)) throw new Error('平台入口未锁定 ' + name);
      return verify(rootOf(selected.package) + selected.path);
    },
  };
}
