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
import { createHash } from 'node:crypto';
import { createRequire } from 'node:module';
import { chmodSync, cpSync, existsSync, lstatSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, realpathSync, renameSync, rmSync, writeFileSync } from 'node:fs';
import { dirname, isAbsolute, join, relative, resolve, sep } from 'node:path';
import { compatible, composition, digest, isDeclaration, visible } from '@mokrew/trait';
import type { Declaration } from '@mokrew/trait';
import { list, componentDeclaration, componentEntries, isPackageIdentity, packageEvidence } from './manifest.js';
import { isGrowthModule } from './module.js';
import type { Access, GrowthMaterial } from './module.js';

type Source = 'builtin' | 'installed' | 'development' | 'remote';
export interface PackageInfo {
  id: string;
  name: string;
  publisher?: string;
  license?: string;
  version: string;
  evidence: string;
  isolation: 'process' | 'local';
  activation: ('startup' | 'dynamic')[];
  access: readonly Access[];
  permissions?: Declaration['permissions'];
  source: Source;
  location?: string;
  format?: string;
}
export interface GrowthPackage extends PackageInfo {
  declaration: Declaration;
  directory?: string;
  files?: Map<string, string>;
  material?: GrowthMaterial;
}
type Saved = Pick<PackageInfo, 'id' | 'version' | 'evidence' | 'source' | 'location'> & { trusted?: string; follow?: boolean };
type Selection = Record<string, string | null>;
interface Lock {
  schema: 1;
  packages: Saved[];
  selected: Selection;
  pending?: Selection;
  trial?: boolean;
  failure?: string;
  revision: number;
}
type Builtin = { license?: string; directory: string; material: GrowthMaterial; declaration: Declaration; access: readonly Access[]; format?: string };
const object = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value);
function selection(value: unknown): value is Selection {
  return object(value) && Object.values(value).every(entry => entry === null || typeof entry === 'string');
}
function savedPackage(value: unknown): value is Saved {
  return object(value) && typeof value.id === 'string' && typeof value.version === 'string' && typeof value.evidence === 'string'
    && typeof value.source === 'string' && ['builtin', 'installed', 'development', 'remote'].includes(value.source)
    && (value.location === undefined || typeof value.location === 'string')
    && (value.trusted === undefined || typeof value.trusted === 'string')
    && (value.follow === undefined || typeof value.follow === 'boolean');
}
function installationLock(value: unknown): value is Lock {
  return object(value) && value.schema === 1 && typeof value.revision === 'number'
    && list(value.packages) && value.packages.every(savedPackage) && selection(value.selected)
    && (value.pending === undefined || selection(value.pending)) && (value.trial === undefined || typeof value.trial === 'boolean')
    && (value.failure === undefined || typeof value.failure === 'string');
}
function read<T>(path: string, check: (value: unknown) => value is T, error: string): T {
  const value: unknown = JSON.parse(readFileSync(path, 'utf8'));
  if (!check(value)) throw new Error(error);
  return value;
}
const hash = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex');
const validHash = (value: string) => /^[a-f0-9]{64}$/u.test(value);
const load = createRequire(import.meta.url);
const describe = (e: unknown) => e instanceof Error ? e.message : String(e);
const maxBytes = 128 * 1024 * 1024;
function checkName(value: string) {
  if (!/^[a-z][a-z\d.-]{1,127}$/u.test(value) || value.endsWith('.') || ['constructor', 'prototype'].includes(value)) {
    throw new Error('Growth ID 无效 ' + value);
  }
}
function safeMember(path: string) {
  if (!path || path.includes('\\') || path.includes(':') || path.includes('\0') || isAbsolute(path)
    || path.split('/').some(name => !name || name === '..' || name === '.' || /[ .]$/u.test(name))) {
    throw new Error('Growth 材料路径无效 ' + path);
  }
}
function contents(directory: string) {
  const files = new Map<string, string>();
  let bytes = 0;
  function walk(path: string, depth: number) {
    if (depth > 48) throw new Error('Growth 材料层级过深');
    for (const entry of readdirSync(path, { withFileTypes: true })) {
      const file = join(path, entry.name);
      const key = relative(directory, file).split(sep).join('/');
      safeMember(key);
      if (entry.isDirectory()) { walk(file, depth + 1); continue }
      if (!entry.isFile()) throw new Error('Growth 材料不允许链接或特殊文件 ' + key);
      bytes += lstatSync(file).size;
      if (files.size >= 20000 || bytes > maxBytes) throw new Error('Growth 包超过大小限制');
      files.set(key, hash(readFileSync(file)));
    }
  }
  walk(directory, 0);
  return files;
}

function describePackage(declaration: Declaration, source: Source, access: readonly Access[], format?: string, license?: string): PackageInfo {
  const isolation = declaration.isolation ?? 'local';
  if (isolation !== 'local' && isolation !== 'process') throw new Error('不支持的运行环境');
  const { id, name, publisher, version, evidence } = declaration;
  if (!evidence) throw new Error('缺少 Growth 材料摘要 ' + id);
  const activation: PackageInfo['activation'] = [...(declaration.activation ?? (isolation === 'process' ? ['dynamic'] : ['startup']))];
  if (typeof name !== 'undefined' && typeof name !== 'string' || typeof publisher !== 'undefined' && typeof publisher !== 'string') {
    throw new Error('Growth 名称或发布者无效');
  }
  return { id, version, name: name || id, isolation, evidence, activation, source, access,
    ...(publisher !== undefined && { publisher }),
    ...(typeof license === 'string' && { license: license.slice(0, 200) }),
    ...(declaration.permissions && { permissions: declaration.permissions }),
    ...(format !== undefined && { format }) };
}

/** Inspect bytes only. Never import plugin code while discovering or displaying it. */
export function inspectPackage(directory: string, source: Source = 'installed', location?: string): GrowthPackage & { directory: string; files: Map<string, string> } {
  const path = realpathSync(directory);
  const files = contents(path);
  if (!files.has('growth.json') || !files.has('package.json')) throw new Error('缺少 growth.json 或 package.json');
  const meta = read(join(path, 'package.json'), isPackageIdentity, 'Growth 包身份无效');
  const manifest = read(join(path, 'growth.json'), isDeclaration, 'Growth 或 Sand 声明无效');
  const raw = { ...manifest, isolation: manifest.isolation ?? 'process' };
  checkName(raw.id);
  const declaration = { ...componentDeclaration(meta, raw), evidence: packageEvidence(files) };
  if (!files.has(declaration.entry.slice(2))) throw new Error('找不到 Growth 入口 ' + declaration.entry);
  const access = declaration.access ?? [];
  if (!list(access) || new Set(access).size !== access.length || access.filter(role => role !== 'storage').length > 1
    || access.some(role => !['storage', 'inspect', 'peers', 'extensions'].includes(role))) {
    throw new Error('Growth 上下文权限无效');
  }
  const format = meta.mokrew?.document?.format;
  if (format && (!/^[a-z][a-z0-9]+$/u.test(format) || !declaration.provides.some(item => item.id === 'mokrew.document.engine.' + format))) {
    throw new Error('文档格式与引擎不符');
  }
  const info = describePackage(declaration, source, access, format, meta.license);
  const executables = declaration.executables ?? [];
  if (!list(executables) || executables.some(file => !files.has(file))) throw new Error('辅助程序材料未锁定');
  if (info.isolation === 'process') {
    const permissions = declaration.permissions ?? {};
    const { read = [], write = [], network = [], commands = [] } = permissions;
    const operationRules = new Map<string, boolean>([
      ['sand.file.readFileSync', !!read.length], ['sand.file.atomicWrite', !!write.length],
      ['sand.network.request', !!network.length], ['sand.process.spawn', !!commands.length],
    ]);
    if (![read, write, network, commands].every(Array.isArray)
      || [...read, ...write].some(path => path !== '$storage' && !isAbsolute(path))
      || network.some(origin => !origin.startsWith('https://') || new URL(origin).origin !== origin)
      || commands.some(item => !isAbsolute(item.file) || !list(item.args) || item.args.some(value => typeof value !== 'string'))
      || declaration.environment.some(need => need.delegate || need.provider || need.trait.operations.some(op =>
        !operationRules.get(need.trait.id + '.' + op)) || declaration.needs.some(n => n.trait.id === need.trait.id))) throw new Error('受限进程的环境权限缺少有效范围');
    if (format || executables.length || access.length || declaration.imports?.length || declaration.children?.length
      || declaration.browser || declaration.dependencies.length || declaration.optionalDependencies.length
      || declaration.needs.some(need => need.isolation && need.isolation !== 'process' || need.delegate)
      || [...declaration.provides, ...declaration.needs.map(need => need.trait)].some(trait => trait.interaction !== 'call')) {
      throw new Error('受限进程仅支持声明的进程间 call 契约');
    }
    declaration.needs = declaration.needs.map(need => ({ ...need, isolation: 'process' }));
  } else {
    if (declaration.children?.length || declaration.resources?.length) componentEntries(declaration, 'growth', [...files.keys()]);
    if (composition(declaration).some(slot => slot.declaration.isolation && slot.declaration.isolation !== 'local')) {
      throw new Error('同进程包不能声明未隔离的进程子项');
    }
  }
  return { ...info, declaration, directory: path, files, ...(location !== undefined && { location }) };
}

function checkedFile(pack: GrowthPackage, file: string) {
  safeMember(file);
  if (!pack.directory) throw new Error('缺少 Growth 目录 ' + pack.id);
  const path = join(pack.directory, file);
  if (!pack.files?.has(file) || realpathSync(path) !== path || hash(readFileSync(path)) !== pack.files.get(file)) {
    throw new Error('Growth 材料发生变化 ' + file);
  }
  return path;
}

export function localMaterial(pack: GrowthPackage): GrowthMaterial {
  const { declaration, directory } = pack;
  if (pack.material) return pack.material;
  if (pack.isolation !== 'local' || !directory) throw new Error('组件不能在宿主中运行');
  const slots = composition(declaration);
  const scripts = new Set(slots.filter(s => s.declaration.browser?.clientOnly).map(s => s.declaration.entry));
  return {
    declaration,
    load(entry) {
      if (scripts.has(entry) || !slots.some(s => s.declaration.entry === entry)
        || packageEvidence(contents(directory)) !== pack.evidence) throw new Error('Growth 装配材料已改变 ' + pack.id);
      const implementation: unknown = load(checkedFile(pack, entry.slice(2)));
      if (!isGrowthModule(implementation)) throw new Error('Growth 缺少启动入口 ' + pack.id);
      return implementation;
    },
    readResource: file => readFileSync(checkedFile(pack, file)),
    readScript(entry, file) {
      if (!scripts.has(entry) || !/^(?:[\w-]+\/)*[\w.-]+\.js$/u.test(file)) return;
      const key = entry.slice(2, -'index.js'.length) + file;
      if (pack.files?.has(key)) return readFileSync(checkedFile(pack, key));
      return undefined;
    },
  };
}

export function publicPackage(pack: GrowthPackage): PackageInfo {
  const { declaration: _declaration, directory: _directory, files: _files, material: _material, ...info } = pack;
  return info;
}

export class GrowthCatalogue {
  readonly packages = new Map<string, GrowthPackage>();
  readonly bundled = new Map<string, GrowthPackage>();
  readonly live = new Map<string, GrowthPackage>();
  readonly errors: string[] = [];
  private state: Lock = { schema: 1, revision: 0, packages: [], selected: {} };
  private readonly lock: string;
  readonly inbox: string;
  private readonly permanent: Set<string>;
  constructor(readonly directory: string, builtins: Builtin[], permanent: string[],
    private readonly write: (file: string, value: string) => void) {
    this.lock = join(directory, 'growth-lock.json');
    this.inbox = join(directory, 'inbox');
    this.permanent = new Set(permanent);
    for (const { declaration, access, format, directory, material, license } of builtins) {
      const pack = declaration.isolation === 'process'
        ? inspectPackage(directory, 'builtin')
        : { ...describePackage(declaration, 'builtin', access, format, license), declaration, material };
      if (pack.evidence !== declaration.evidence) throw new Error('随包材料不符 ' + pack.id);
      this.bundled.set(pack.id, pack);
      this.packages.set(pack.evidence, pack);
    }
    if (existsSync(this.lock)) {
      const saved = read(this.lock, installationLock, 'Growth 安装记录无效');
      this.state = saved;
      if (saved.trial) this.reject('上次装配未完成，已恢复原有选择');
      if (this.state.failure) this.errors.push(this.state.failure);
      for (const item of saved.packages) {
        try {
          const location = this.packagePath(item);
          const pack = inspectPackage(location, item.source, item.location);
          if (item.id !== pack.id || item.version !== pack.version || item.evidence !== pack.evidence
            || (pack.isolation === 'local' || pack.declaration.environment.length) && item.trusted !== pack.evidence) throw new Error('材料已改变或未授权，需重新安装');
          this.packages.set(pack.evidence, pack);
        } catch (error) { this.errors.push(item.id + ' · ' + describe(error)) }
      }
    }
    if (this.state.pending) {
      this.save({ ...this.state, trial: true });
      for (const [id, key] of Object.entries(this.selection)) {
        if (key && this.packages.get(key)?.id !== id) {
          const failure = id + ' 的待启用材料已改变，已恢复原有选择';
          this.reject(failure);
          this.errors.push(failure);
          break;
        }
      }
    }
    for (const item of this.resolve(this.selection).values()) this.live.set(item.id, item);
  }
  get modified() { return this.live.size !== this.bundled.size || [...this.live.values()].some(pack => pack.source !== 'builtin') }
  private get formats() {
    return [...this.live.values()].filter((pack): pack is GrowthPackage & { format: string } => !!pack.format);
  }
  private get workspace() {
    return [...this.bundled.values()].some(pack => pack.format) ? undefined :
      this.formats.find(pack => pack.files?.has('dist/ui/workspace.js'));
  }
  presentation(path: string, body: Buffer, extensions: Readonly<Record<string, readonly string[]>>) {
    if (!this.modified) return body;
    if (path === '/panels.css') {
      const pieces = [body];
      if (this.workspace?.files?.has('workspace.css')) pieces.push(readFileSync(checkedFile(this.workspace, 'workspace.css')));
      for (const pack of this.live.values()) if (pack.isolation === 'local' && pack.files?.has('panels.css')) {
        pieces.push(readFileSync(checkedFile(pack, 'panels.css')));
      }
      return Buffer.concat(pieces);
    }
    const editors = Object.fromEntries(this.formats.filter(p => Object.hasOwn(extensions, p.format))
      .map(p => [p.format, extensions[p.format]]));
    return Buffer.from(body.toString('utf8').replace(/data-document-editors='[^']*'/u,
      "data-document-editors='" + JSON.stringify(editors) + "'" +
      (this.workspace ? ' data-document-workspace="' + this.workspace.format + '"' : '')));
  }
  private projection?: string;
  /** Keep one document skill for mixed releases. Copy the selected guides into
   * a derived read-only directory, leaving the installed bundles untouched. */
  projectDocuments(bundled: string) {
    if (!this.modified) return;
    const formats = this.formats;
    const original = [...this.bundled.values()].filter(item => item.format);
    if (formats.length === original.length && formats.every(pack => pack.source === 'builtin')) return;
    const target = join(this.directory, 'projections', this.fingerprint, 'skills');
    const dest = join(target, 'document');
    const guides: string[] = [];
    const names: string[] = [];
    let template = '';
    for (const pack of formats) {
      const source = join(pack.directory ? join(pack.directory, 'skills') : bundled, 'document');
      const format = pack.format;
      const file = join(source, 'SKILL.md');
      if (!existsSync(file) || !existsSync(join(source, format, 'guide.md'))) continue;
      const content = readFileSync(file, 'utf8');
      const line = content.split('\n').find(row => row.includes('](' + format + '/guide.md)'));
      if (!line) continue;
      if (!template) {
        template = content;
        cpSync(join(source, 'common'), join(dest, 'common'), { recursive: true });
      }
      guides.push(line);
      names.push(format);
      cpSync(join(source, format), join(dest, format), { recursive: true });
    }
    this.projection = target;
    if (names.length) {
      const body = template.replace(/(?:^- \[[^\]]+\]\(\w+\/guide\.md\).*\n)+/gmu, () => guides.join('\n') + '\n')
        .replace(/"path":"\w+\/guide\.md"/u, '"path":"' + names[0] + '/guide.md"')
        .replace(/(创建、读取、编辑、渲染和保存 )[\w、]+/u, (_, prefix: string) => prefix + names.map(name => name.toUpperCase()).join('、'));
      this.write(join(dest, 'SKILL.md'), body);
    }
  }
  get projectedDocuments() { return this.projection }
  skillRoots() {
    const sources = [...this.live.values()].flatMap(pack => pack.isolation === 'local' && pack.directory && pack.files &&
      [...pack.files.keys()].some(file => /^skills\/[^/]+\/SKILL\.md$/u.test(file)) ? [join(pack.directory, 'skills')] : []);
    if (this.projection) sources.push(this.projection);
    return sources;
  }
  get selection() { return this.state.pending ?? this.state.selected }
  // Agent builds run from a verified copy. Watch the source, never execute a changed directory implicitly.
  developmentFolders(scope: 'all' | 'selected') {
    return this.state.packages.flatMap(item => item.location && (item.source === 'development' || item.follow)
      && (scope === 'all' || this.selection[item.id] === item.evidence) ? [{ id: item.id, path: item.location, evidence: item.evidence,
        development: item.source === 'development' }] : []);
  }
  testing(pack: GrowthPackage) {
    return this.state.trial && this.state.pending?.[pack.id] === pack.evidence && this.state.selected[pack.id] !== pack.evidence;
  }
  get revision() { return this.state.revision }
  get pending() { return Boolean(this.state.pending) }
  // Called only from the authenticated local license panel. Clients select a
  // verified version, never a filesystem path or an arbitrary package member.
  notices(evidence?: unknown) {
    if (evidence === undefined) return [...this.packages.values()]
      .filter(pack => pack.source !== 'builtin' && pack.directory && pack.files)
      .map(({id,version,license,evidence})=>({id,version,license,evidence}));
    const pack = typeof evidence === 'string' ? this.packages.get(evidence) : undefined;
    if (!pack?.directory || !pack.files || pack.source === 'builtin') throw new Error('未知的 Growth 版本');
    const files = pack.files;
    const documents = ['LICENSE','LICENSE.txt','LICENSE.md','LICENSE.zh-CN','NOTICE','NOTICE.txt',
      'THIRD-PARTY-NOTICES.md','THIRD-PARTY-NOTICES.txt','LICENSES/third-party/THIRD-PARTY-NOTICES.txt'];
    return { text: [pack.id+' '+pack.version,pack.license,...documents.filter(file=>files.has(file)).map(file=>{
      const path = checkedFile(pack,file);
      if (lstatSync(path).size > 8*1024*1024) throw new Error('许可文件过大，请在包内查看');
      const body=readFileSync(path);
      if (hash(body)!==files.get(file)) throw new Error('Growth 声明已改变');
      return file+'\n\n'+body.toString('utf8');
    })].filter(Boolean).join('\n\n--------------------\n\n') };
  }
  protected(id: string) { return this.permanent.has(id) }
  get fingerprint() {
    return digest([...this.live.values()].map(pack => [pack.id, pack.evidence]).sort());
  }
  private resolve(selection: Selection) {
    const result = new Map(this.bundled);
    for (const [id, evidence] of Object.entries(selection)) {
      const pack = evidence && this.packages.get(evidence);
      if (this.protected(id)) continue;
      if (evidence === null) result.delete(id);
      else if (pack && pack.id === id) result.set(id, pack);
    }
    return result;
  }
  selected(id: string) {
    const key = Object.hasOwn(this.selection, id) ? this.selection[id] : this.bundled.get(id)?.evidence;
    return key ? this.packages.get(key) : undefined;
  }
  private save(state: Lock) {
    mkdirSync(this.directory, { recursive: true, mode: 0o700 });
    const next = { ...state, revision: state.revision + 1 };
    this.write(this.lock, JSON.stringify(next, null, 2) + '\n');
    this.state = next;
  }
  confirm() {
    const { pending, failure: _failure, ...state } = this.state;
    if (state.trial && pending) this.save({ ...state, selected: pending, trial: false });
  }
  reject(failure: string) {
    const { pending: _pending, ...state } = this.state;
    if (state.trial) this.save({ ...state, trial: false, failure });
  }
  private packagePath(item: Saved) {
    checkName(item.id);
    if (!validHash(item.evidence) || !/^\d+\.\d+\.\d+$/u.test(item.version)) throw new Error('安装记录无效');
    if (item.source === 'development') {
      if (!item.location) throw new Error('缺少 Growth 开发目录 ' + item.id);
      return item.location;
    }
    return join(this.directory, 'packages', item.id, item.version, item.evidence);
  }
  private stage() {
    const staging = join(this.directory, 'staging');
    mkdirSync(staging, { recursive: true, mode: 0o700 });
    return mkdtempSync(join(staging, 'candidate-'));
  }
  async inspect(source: string, development: boolean, signal: AbortSignal, request: typeof fetch, install?: { digest: string; trust: boolean; grant: boolean; follow?: boolean }) {
    const remote = /^https:\/\//iu.test(source);
    const url = remote ? new URL(source) : undefined;
    if (url && (url.username || url.password || url.search || url.hash)) throw new Error('请提供不含凭据、查询参数和片段的 HTTPS 归档地址');
    const location = url?.href ?? realpathSync(resolve(source));
    const archive = remote || lstatSync(location).isFile();
    if (development && archive) throw new Error('开发目录必须是本地文件夹');
    const staging = archive || install && !development ? this.stage() : undefined;
    try {
      if (archive && staging) {
        if (!remote && lstatSync(location).size > maxBytes * 1.4) throw new Error('Growth 文件过大');
        const bytes = remote ? await download(location, signal, request) : readFileSync(location);
        extract(bytes, staging);
      }
      let pack = inspectPackage(archive && staging ? staging : location, development ? 'development' : remote ? 'remote' : 'installed', location);
      if (!install) return pack;
      if (pack.evidence !== install.digest || pack.isolation === 'local' && !install.trust || pack.declaration.environment.length && pack.isolation === 'process' && !install.grant) {
        throw new Error('请核对当前 Growth 摘要并明确授权所请求的运行权限');
      }
      if (this.protected(pack.id)) throw new Error('引导组件必须随发行材料更新 ' + pack.id);
      const installed = this.packages.get(pack.evidence);
      if (installed) return installed;
      if (staging && !archive) for (const file of pack.files.keys()) {
        const target = join(staging, file);
        mkdirSync(dirname(target), { recursive: true });
        writeFileSync(target, readFileSync(checkedFile(pack, file)), { flag: 'wx' });
      }
      signal.throwIfAborted();
      const saved: Saved = { id: pack.id, version: pack.version, evidence: pack.evidence, source: pack.source,
        ...(location !== undefined && { location }),
        ...(!archive && !development && install.follow && { follow: true }),
        ...((pack.isolation === 'local' || pack.declaration.environment.length) && { trusted: pack.evidence }) };
      const target = this.packagePath(saved);
      if (staging && !existsSync(target)) {
        for (const file of pack.declaration.executables ?? []) chmodSync(join(staging, file), 0o700);
        mkdirSync(dirname(target), { recursive: true });
        renameSync(staging, target);
      }
      pack = inspectPackage(target, saved.source, location);
      if (pack.evidence !== saved.evidence) throw new Error('Growth 安装材料已改变');
      this.save({ ...this.state, packages: [...this.state.packages.filter(item => item.evidence !== pack.evidence), saved] });
      this.packages.set(pack.evidence, pack);
      return pack;
    } finally { if (staging) rmSync(staging, { force: true, recursive: true }) }
  }
  remove(pack: GrowthPackage) {
    if (pack.source === 'builtin' || this.live.get(pack.id) === pack || this.selected(pack.id) === pack
      || this.state.selected[pack.id] === pack.evidence) throw new Error('请先停用此版本，按提示重启后再卸载');
    this.save({ ...this.state, packages: this.state.packages.filter(item => item.evidence !== pack.evidence) });
    this.packages.delete(pack.evidence);
    if (pack.source === 'installed' || pack.source === 'remote') {
      const path = this.packagePath(pack);
      if (realpathSync(path) !== path) throw new Error('安装目录已改变');
      rmSync(path, { recursive: true, force: true });
    }
  }
  plan(id: string, candidate?: GrowthPackage) {
    if (this.protected(id) || candidate && candidate.id !== id) throw new Error('不能替换引导组件 ' + id);
    const selection = { ...this.selection, [id]: candidate?.evidence ?? null };
    if (candidate === this.bundled.get(id) || !candidate && !this.bundled.has(id)) delete selection[id];
    const desired = this.resolve(selection);
    const slots = [...desired.values()].flatMap(pkg => composition(pkg.declaration));
    const keys = new Set<string>();
    for (const slot of slots) {
      const { declaration, position } = slot;
      for (const trait of declaration.provides) if (trait.key && visible(undefined, slot, trait)) {
        const key = trait.id + '/' + trait.key;
        if (keys.has(key)) throw new Error('重复的 Trait 选配键 ' + key);
        keys.add(key);
      }
      for (const key of declaration.dependencies) if (!slots.some(other => other.position === key)) throw new Error(position + ' 需要 ' + key);
      for (const need of declaration.needs) {
        const providers = slots.filter(other => visible(slot, other, need.trait)
          && other.declaration.provides.some(trait => compatible(need, trait, { id: other.position, isolation: other.declaration.isolation ?? 'local' }))
          && (other.declaration.isolation !== 'process' || need.provider || need.isolation || declaration.isolation === 'process'));
        if (!providers.length && !need.optional) throw new Error(position + ' 需要 ' + need.trait.id);
        if (providers.length > 1 && !need.optional && providers.some(p => p.position === id)) throw new Error('多个候选同时满足 ' + need.trait.id);
      }
    }
    const current = this.live.get(id);
    const restart = [current, candidate].some(p => p && (!p.activation.includes('dynamic') || p.format
      || p.source === 'development' && p.isolation === 'local' || p.access.length)) || slots.some(s => s.position !== id && !s.position.startsWith(id + '/')
      && (s.declaration.isolation !== 'process' || current && candidate) && s.declaration.needs.some(need =>
        [current, candidate].some(pkg => pkg?.declaration.provides.some(t => t.id === need.trait.id && !(t.key && need.optional)))));
    if (restart && candidate && !candidate.activation.includes('startup') && candidate.isolation !== 'process') {
      throw new Error('当前组合需要启动装配，请声明 startup');
    }
    return { restart, selection };
  }
  commit(id: string, pack: GrowthPackage | undefined, plan: ReturnType<GrowthCatalogue['plan']>) {
    const selected = { ...this.state.selected };
    if (!plan.restart) {
      const selection = plan.selection[id];
      if (selection !== undefined && Object.hasOwn(plan.selection, id)) selected[id] = selection;
      else delete selected[id];
    }
    const pending = digest(plan.selection) === digest(selected) ? undefined : plan.selection;
    const { pending: _previous, failure: _failure, ...state } = this.state;
    this.save({ ...state, selected, ...(pending && { pending }) });
    if (!plan.restart) {
      if (pack) this.live.set(id, pack); else this.live.delete(id);
    }
  }
}

async function download(location: string, signal: AbortSignal, request: typeof fetch) {
  const response = await request(location, { signal: AbortSignal.any([signal, AbortSignal.timeout(30000)]), redirect: 'error', credentials: 'omit' });
  if (!response.ok || !response.body) throw new Error('下载 Growth 失败 ' + response.status);
  const chunks: Buffer[] = [];
  let size = 0;
  const reader = response.body.getReader();
  while (true) {
    const { value: chunk, done } = await reader.read();
    if (done) break;
    if ((size += chunk.length) > maxBytes * 1.4) { await reader.cancel(); throw new Error('Growth 下载过大') }
    chunks.push(Buffer.from(chunk));
  }
  return Buffer.concat(chunks);
}
function extract(bytes: Buffer, root: string) {
  if (bytes.length > maxBytes * 1.4) throw new Error('Growth 文件过大');
  const archive: unknown = JSON.parse(bytes.toString('utf8'));
  if (!object(archive) || archive.schema !== 'mokrew.growth/1' || !list(archive.files) || archive.files.length > 20000) throw new Error('Growth 归档无效');
  let size = 0;
  for (const item of archive.files) {
    if (!list(item) || item.length !== 2) throw new Error('Growth 归档成员无效');
    const [file, data] = item;
    if (typeof file !== 'string' || typeof data !== 'string') throw new Error('Growth 归档成员无效');
    safeMember(file);
    if (file.split('/').length > 49 || (size += Buffer.byteLength(data, 'base64')) > maxBytes) throw new Error('Growth 包超过大小限制');
    const path = join(root, file);
    mkdirSync(dirname(path), { recursive: true });
    writeFileSync(path, Buffer.from(data, 'base64'), { flag: 'wx' });
  }
  if (packageEvidence(contents(root)) !== archive.digest) throw new Error('Growth 归档摘要不符');
}
