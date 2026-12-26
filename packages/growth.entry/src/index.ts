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
import { DeviceHost } from './devices.js';
import { mobileProjection } from './mobile-preview.js';
import { versionOf } from '@mokrew/contracts/file-text';
import { documentEngine } from '@mokrew/contracts/document-engine';
import { canvasSand, mobileFileReader } from '@mokrew/contracts/environment-traits';
import { accountEvents, browser, growthExports, skills, diagnosticReader, documentState, environment, extensions, fileChanges, mcp, modelSnapshot, peers, resources, session, settings, templates, terminals, toolkit, workspace } from '@mokrew/contracts/domain';
import { record } from '@mokrew/contracts/schema';
import { type Operation, operationAt } from '@mokrew/contracts/operations';
import type { ExecutionEntry, EventCursor } from '@mokrew/contracts/entries';
import type { Peers } from '@mokrew/growth.peers/peers';
import type { Resources } from '@mokrew/growth.resources/resources';
import type { Store } from '@mokrew/storage';
import type { Tree, Wiring } from '@mokrew/growth';
import type { EntryContext } from '@mokrew/growth/module';

function sources(wiring: Wiring) {
  return {
    workspace: wiring.use(workspace), templates: wiring.use(templates), resources: wiring.use(resources),
    model: wiring.use(modelSnapshot), toolkit: wiring.use(toolkit), session: wiring.use(session), settings: wiring.use(settings),
    mcp: wiring.use(mcp), browser: wiring.use(browser), terminals: wiring.use(terminals),
    peers: wiring.use(peers), extensions: wiring.use(extensions), documents: wiring.use(documentState), environment: wiring.use(environment),
    diagnostics: wiring.use(diagnosticReader), account: wiring.use(accountEvents), files: wiring.use(fileChanges),
  };
}
type Sources = ReturnType<typeof sources>;
function project(state: Sources, version: string, data: Store, tree: Pick<Tree, 'instances' | 'declarations'>, actions: string[], includeSessions = true, fileObserver?: unknown) {
  const ready = new Set(tree.instances().map(instance => instance.id));
  const declarations = tree.declarations().filter(growth => ready.has(growth.id));
  return {
    tree: data.read().treeId, version, revision: data.read().revision,
    ...state.workspace.snapshot(), ...state.session.snapshot(includeSessions), templates: state.templates.templates(),
    ...state.resources.snapshot(), ...state.model.snapshot(), ...state.settings.snapshot(),
    mcpServers: state.mcp.list(), mcpInputs: state.mcp.inputs(),
    browser: state.browser.list(), externalBrowsers: state.browser.externalBrowsers(), ...state.terminals.snapshot(),
    peers: state.peers.display(), extensions: state.extensions.display(), environment: state.environment.snapshot(),
    diagnostics: state.diagnostics.snapshot(), account: state.account.snapshot(),
    fileRevisions: state.files.snapshot(fileObserver),
    available: { actions, views: [...new Set(declarations.flatMap(growth => growth.views ?? []))],
      tools: state.toolkit.available().map(tool => tool.name), homeDraftSlots: true },
  };
}
export interface Entry {
  dispatch(action: string, params?: unknown, signal?: AbortSignal, source?: ExecutionEntry): Promise<unknown>;
  snapshot(): ReturnType<typeof project> & { cursor: EventCursor };
  cursor(): EventCursor;
  subscribe(listener: (cursor: EventCursor) => void): () => void;
  recover(): Promise<void>;
  asset(id: string, signal: AbortSignal, range?: string): ReturnType<Resources['stream']>;
  acceptPeer(identity: string, token: string, data: Record<string, unknown>, signal: AbortSignal): ReturnType<Peers['accept']>;
}
export type ClientEntry = Pick<Entry, 'dispatch' | 'cursor' | 'subscribe' | 'asset'>;

export function start(wiring: Wiring, { tree, store, version }: EntryContext): Entry & { release(): void } {
  const owner = sources(wiring);
  let sequence = 0;
  const cursor = () => ({ tree: tree.seed.tree, boot: tree.seed.incarnation, sequence });
  const listeners = new Set<(cursor: EventCursor) => void>();
  const publish = () => {
    sequence += 1;
    const update = cursor();
    for (const listener of listeners) {
      try { listener(update) } catch { listeners.delete(listener) }
    }
  };
  store.listeners.add(publish);
  const unsubscribe = [owner.session.subscribe(publish), owner.browser.subscribe(publish), owner.terminals.subscribe(publish),
    owner.environment.subscribe(publish), owner.mcp.subscribe(publish), owner.diagnostics.subscribe(publish),
    owner.account.subscribe(publish), owner.files.subscribe(publish)];
  const actions = new Map<string, Operation>();
  const clientBound = new Set(['message.send', 'message.retry', 'message.queue', 'question.answer',
    'goal.set', 'goal.edit', 'goal.resume', 'draft.submit', 'tool.catalog', 'tool.invoke']);
  const snapshot = (fileObserver?: unknown) => ({ ...project(owner, version, store, tree, [...actions.keys()], true, fileObserver), cursor: cursor() });
  for (const { trait: contract } of wiring.declaration.needs.filter(item => item.trait.id.endsWith('.operations'))) {
    const bound = wiring.use(contract);
    for (const action of contract.operations) {
      if (actions.has(action)) throw new Error('入口动作重复 ' + action);
      const operation = operationAt(bound, action);
      if (!operation) throw new Error('未绑定入口动作 ' + action);
      actions.set(action, operation);
    }
  }
  const exports=wiring.use(growthExports), library=wiring.use(skills);
  const devices = new DeviceHost(owner.account, {
    snapshot, files:wiring.use(mobileFileReader),
    project:mobileProjection(wiring.use(canvasSand),format=>wiring.optional(documentEngine(format))),
    skillFile(id,path) {
      const {bytes}=library.readSkillFile(id,path);
      if (bytes.length>600000 || bytes.includes(0)) throw new Error('无法读取此技能资料');
      return {body:bytes.toString('utf8'),version:versionOf(bytes)};
    },
    observePage:(session,id,action,signal)=>owner.browser.observePeer(session,id,action,signal),
    peerExports:()=>exports.peerExports(),
    readExport:(capability,input,signal)=>exports.readExport(capability,input,signal),
    async run(op, args, signal) {
      signal.throwIfAborted();
      const fn=actions.get(op);
      if (!fn) throw new Error('运行端不支持该操作');
      return fn(clientBound.has(op) ? {...args,clientEntry:'peer'} : args,signal);
    },
  });
  actions.set('account.devices',(args,signal)=>devices.manage(args,signal));
  actions.set('runtime.status', () => ({ version, ...tree.seed.identity(), pid: process.pid, state: 'ready' }));
  actions.set('runtime.growths', () => tree.declarations());
  actions.set('runtime.observeFiles', args => owner.files.observe(args.client, args.paths));
  actions.set('runtime.snapshot', args => {
    if (args.sessionRevision !== store.read().revision || args.sessionBoot !== tree.seed.incarnation) return snapshot(args.fileObserver);
    const { sessions: _sessions, ...live } = project(owner, version, store, tree, [...actions.keys()], false, args.fileObserver);
    return { ...live, cursor: cursor() };
  });
  return {
    async dispatch(action, params = {}, signal = new AbortController().signal, source = 'cli') {
      signal.throwIfAborted();
      const invoke = actions.get(action);
      if (!invoke) throw new Error('未知操作 ' + action);
      const args = record(params);
      return invoke(clientBound.has(action) || action.startsWith('browser.') ? { ...args, clientEntry: source } : args, signal);
    },
    snapshot,
    cursor,
    subscribe(listener) {
      listeners.add(listener);
      return () => { listeners.delete(listener) };
    },
    async recover() {
      await owner.extensions.prepare();
      owner.documents.recover();
      owner.account.recover();
      await owner.browser.recover();
      await owner.session.recover(owner.extensions.display().entries);
      void owner.mcp.warm();
    },
    asset: (id, signal, range) => owner.resources.stream(id, signal, range),
    acceptPeer: (identity, token, data, signal) => owner.peers.accept(identity, token, data, signal),
    release: () => {
      devices.close();
      store.listeners.delete(publish);
      for (const stop of unsubscribe) stop();
      listeners.clear();
    },
  };
}
export function release(owner: ReturnType<typeof start>): void { owner.release() }
