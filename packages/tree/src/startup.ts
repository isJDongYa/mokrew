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
import { server } from '@mokrew/contracts/server';
import { client, entry, resources, session, toolkit } from '@mokrew/contracts/domain';
import { omitUndefined, isObject } from '@mokrew/contracts/field-values';
import { randomUUID } from 'node:crypto';
import { join } from 'node:path';
import { createRequire } from 'node:module';
import { Tree } from '@mokrew/growth';
import type { Growth } from '@mokrew/growth';
import { tty, tuiFramework } from '@mokrew/contracts/tui';
import type { TuiFrontend } from '@mokrew/contracts/tui';
import { contextFor, definition, isGrowthModule } from '@mokrew/growth/module';
import type { GrowthMaterial, RootContext } from '@mokrew/growth/module';
import { receiptIssuer, supportsTrait, traitValue } from '@mokrew/trait';
import type { Entry } from '@mokrew/growth.entry';
import type { EntryName, EventCursor } from '@mokrew/contracts/entries';
import type { BrowserHost } from '@mokrew/contracts/environment';
import type { ServerEntry, ServerOptions, ServerPlatform } from '@mokrew/contracts/server';
import type { Seed, SeedJournal } from '@mokrew/seed';
import type { Sand, Soil } from '@mokrew/soil';
import { GrowthCatalogue, localMaterial } from '@mokrew/growth/catalogue';
import { documentExtensions } from '@mokrew/contracts/file-format';
import { Store, atomicWrite } from '@mokrew/storage';
import { licenseInfo, licenseText, licensing } from './licensing.js';
import { installation, installedVersion } from './installation.js';

export const appVersion = installedVersion();
const load = createRequire(import.meta.url);
function checkedModule<T>(path: string, check: (value: unknown) => value is T): T {
  const implementation: unknown = load(path);
  if (!check(implementation)) throw new Error('组件入口不符合接口 ' + path);
  return implementation;
}
function implementsClass(value: unknown, methods: string[]) {
  if (typeof value !== 'function') return false;
  const prototype: unknown = value.prototype;
  return isObject(prototype) && methods.every(method => typeof prototype[method] === 'function');
}
function soilModule(value: unknown): value is { Soil: typeof Soil } {
  return isObject(value) && implementsClass(value.Soil, ['declarations', 'checkpoint', 'bind', 'close']);
}
function seedModule(value: unknown): value is { Seed: typeof Seed; SeedJournal: typeof SeedJournal } {
  return isObject(value) && implementsClass(value.Seed, ['facts', 'identity', 'register', 'enroll', 'prepare', 'commit'])
    && implementsClass(value.SeedJournal, ['load', 'save']);
}
type SandModule = {
  open(context: Parameters<Sand['open']>[0], vault: Store['vault'], host?: BrowserHost): object;
  close?: Sand['close'];
};
function sandModule(value: unknown): value is SandModule {
  return isObject(value) && typeof value.open === 'function' && (value.close === undefined || typeof value.close === 'function');
}
function isTuiFrontend(value: object): value is TuiFrontend {
  return supportsTrait(value, tuiFramework) && 'readAttachment' in value && typeof value.readAttachment === 'function';
}
function standaloneSand(value: unknown): value is Pick<Sand, 'open' | 'close'> {
  return sandModule(value);
}
function standaloneGrowth(value: unknown): value is Omit<Growth<object>, 'declaration'> {
  return isGrowthModule(value) && (!('child' in value) || value.child === undefined || typeof value.child === 'function');
}

class RejectedComposition extends Error {
  constructor(cause: unknown, readonly released: Promise<void>) {
    super(String(cause), { cause });
  }
}

export class RunningTree {
  /** Retry once with the last confirmed selection, after releasing the failed
   * Tree's workers, leases and database writer. Never retry listener errors. */
  static async open(directory: string, browserHost?: BrowserHost) {
    let runtime: RunningTree | undefined;
    try {
      runtime = new RunningTree(directory, browserHost);
      await runtime.prepare();
      return runtime;
    } catch (error) {
      await runtime?.close().catch(() => undefined);
      if (!(error instanceof RejectedComposition)) throw error;
      await error.released;
      return new RunningTree(directory, browserHost);
    }
  }

  readonly store: Store;
  readonly tree: Tree;
  private readonly legal: Pick<ServerPlatform,'licenseText'|'licenseAction'>;
  readonly browserMaterial: (path: string) => string | undefined;
  private readonly entry: Entry & ServerEntry;
  private readonly catalogue: GrowthCatalogue;
  private readiness?: Promise<void>;
  private closing?: Promise<void>;

  constructor(directory?: string, browserHost?: BrowserHost) {
    const release = installation();
    this.browserMaterial = release.browserMaterial;
    const info = licenseInfo(release);
    this.legal = {
      licenseText: key => licenseText(key,release),
      licenseAction: request => request.action === 'growth-notices'
        ? this.catalogue.notices(request.evidence) : licensing(this.directory,info,request),
    };
    this.store = new Store(directory);
    let tree: Tree | undefined;
    let trial: GrowthCatalogue | undefined;
    try {
      const material = (part: typeof release.root): GrowthMaterial => ({
        declaration: part.declaration, load: entry => checkedModule(part.entry(entry), isGrowthModule), readResource: part.readResource, readScript: part.readScript,
      });
      const bundled = release.components.filter(part => part.kind === 'growth').map(part => omitUndefined({
        ...part, directory: join(release.directory, 'node_modules', part.package), material: material(part),
      }));
      const catalogue = trial = this.catalogue = new GrowthCatalogue(this.store.paths.growths, bundled, release.bootstrap, atomicWrite);
      catalogue.projectDocuments(join(release.directory, 'node_modules/@mokrew/growth.skills/skills'));
      const { Soil: Environment } = checkedModule(release.soil.entry(), soilModule);
      const sand = release.components.filter(part => part.kind === 'sand').map((part): Sand => {
        let artifact: SandModule | undefined;
        return {
          declaration: part.declaration,
          open: wiring => {
            artifact = checkedModule(part.entry(), sandModule);
            const host = part.declaration.provides.some(trait => trait.id === 'sand.window') ? browserHost : undefined;
            return artifact.open(wiring, this.store.vault, host);
          },
          close: provider => artifact?.close?.(provider),
        };
      });
      const soil = new Environment(sand, release.choices.sand);
      const { Seed: Authority, SeedJournal: Journal } = checkedModule(release.seed.entry(), seedModule);
      const issuer = receiptIssuer();
      const evidence = catalogue.modified ? release.evidence + '/' + catalogue.fingerprint : release.evidence;
      const seed = new Authority(this.store.read().treeId, evidence, issuer, new Journal(this.store.paths.seed),
        release.version + '/' + evidence, release.root.declaration.id);
      const installed = new Set([...catalogue.live.values()].map(pack => pack.id));
      this.tree = tree = new Tree({ seed, issuer, soil, root: release.root.declaration.id,
        choices: release.choices.growth, installed });
      const runtime = tree;
      const context: RootContext = { version: release.version, install: () => {
        for (const pack of catalogue.live.values()) {
          if (pack.id === release.root.declaration.id || pack.isolation === 'process') continue;
          runtime.register(definition(localMaterial(pack), contextFor(release.version, pack.access, runtime, this.store, catalogue)));
        }
      } };
      const root = tree.start(tree.register(definition(material(release.root), Object.freeze(context))));
      if (!supportsTrait(root, entry) || !supportsTrait(root, server)) throw new Error('运行端入口缺少必需的方法');
      this.entry = root;
      for (const pack of catalogue.live.values()) {
        if (pack.source !== 'builtin' && pack.isolation === 'local') tree.startById(pack.id);
      }
    } catch (error) {
      const released = tree ? tree.close().catch(() => undefined).finally(() => this.store.close())
        : Promise.resolve(this.store.close());
      if (trial?.pending) {
        trial.reject(String(error));
        throw new RejectedComposition(error, released);
      }
      throw error;
    }
  }
  get directory() { return this.store.directory }
  get sessions() { return traitValue(this.tree.startById('mokrew.sessions'), session) }
  get tools() { return traitValue(this.tree.startById('mokrew.tools'), toolkit) }
  get resources() { return traitValue(this.tree.startById('mokrew.resources'), resources) }

  prepare(): Promise<void> {
    return this.readiness ??= this.entry.recover().then(() => {
      if (this.closing) throw new Error('运行端正在退出');
      this.catalogue.confirm();
    }).catch((error: unknown) => {
      if (!this.catalogue.pending) throw error;
      this.catalogue.reject(String(error));
      throw new RejectedComposition(error, this.close());
    });
  }
  async listen(options: ServerOptions | undefined, platform: ServerPlatform) {
    await this.prepare();
    if (this.closing) throw new Error('运行端正在退出');
    return this.entry.listen(options, {
      ...platform,
      ...this.legal,
      presentation: (path, body) => this.catalogue.presentation(path, body, documentExtensions),
    });
  }
  close(): Promise<void> { return this.closing ??= this.tree.close().finally(() => this.store.close()) }
  snapshot() { return this.entry.snapshot() }
  private client(name: EntryName) { return traitValue(this.tree.startById('mokrew.' + name), client) }
  cursor(name: EntryName) { return this.client(name).cursor() }
  subscribe(name: EntryName, listener: (cursor: EventCursor) => void): () => void { return this.client(name).subscribe(listener) }
  asset(id: string, signal: AbortSignal, name: EntryName = 'web') { return this.client(name).asset(id, signal) }
  acceptPeer(identity: string, token: string, data: Record<string, unknown>, signal: AbortSignal) {
    return this.entry.acceptPeer(identity, token, data, signal);
  }

  async dispatch(action: string, params?: unknown, signal?: AbortSignal, name: EntryName = 'cli') {
    if (this.closing) throw new Error('运行端正在退出');
    await this.prepare();
    if (this.closing) throw new Error('运行端正在退出');
    return this.client(name).dispatch(action, params, signal);
  }
}

export async function withTuiFramework<T>(use: (framework: TuiFrontend) => Promise<T>): Promise<T> {
  const release = installation();
  const frontend = release.components.find(part => part.kind === 'growth' && part.declaration.id === 'mokrew.tui');
  if (!frontend) throw new Error('未安装 TUI 入口 Growth');
  const { Soil: Environment } = checkedModule(release.soil.entry(), soilModule);
  const { Seed: Authority } = checkedModule(release.seed.entry(), seedModule);
  const sands = release.components.filter(part => part.kind === 'sand'
    && part.declaration.provides.some(trait => trait.id === tty.id
      || frontend.declaration.environment.some(need => need.trait.id === trait.id))).map(part => {
      const implementation = checkedModule(part.entry(), standaloneSand);
      return { declaration: part.declaration, open: implementation.open, ...(implementation.close && { close: implementation.close }) };
    });
  const issuer = receiptIssuer();
  const seed = new Authority(randomUUID(), release.evidence, issuer, undefined, release.version, frontend.declaration.id);
  const soil = new Environment(sands, release.choices.sand);
  const tree = new Tree({ seed, issuer, soil, root: frontend.declaration.id, choices: release.choices.growth });
  try {
    // The display Tree owns the local TTY. Its business client lives on the launcher side.
    for (const part of release.components.filter(part => part.kind === 'growth'
      && (part === frontend || part.declaration.provides.some(trait => trait.id === tuiFramework.id)))) {
      const implementation = checkedModule(part.entry(), standaloneGrowth);
      tree.register({ ...implementation, declaration: part.declaration });
    }
    const view = tree.startById(frontend.declaration.id);
    if (!isTuiFrontend(view)) throw new Error('终端界面缺少必需的方法');
    return await use(view);
  } finally { await tree.close() }
}
