#!/usr/bin/env node
import { randomUUID } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { emitKeypressEvents } from 'node:readline';
import { PassThrough } from 'node:stream';
import { StringDecoder } from 'node:string_decoder';
import { setTimeout as delay } from 'node:timers/promises';
import { changeLayout, docksBelowThreshold, extent, initialLayout, menuRect, sessionDraftKey, sessionTreeRows, showSession, syncSessionTabs, tabKey, validLayout, visibleDocks } from '@mokrew/workbench/workbench';
import type { Direction, DockAction, Layout, Rect, SessionHome, SessionTreeRow, Tab } from '@mokrew/workbench/workbench';
import { availableViews, languages, paletteCandidates, runPalette, say, tabLabel, thinkingChoices, viewTab } from '@mokrew/workbench/workbench-ui';
import type { Label, Language, Snapshot, WorkbenchActions } from '@mokrew/workbench/workbench-ui';
import { clientFor, storagePaths } from '@mokrew/tree/transport';
import type { Client } from '@mokrew/tree/transport';
import { newerThan } from '@mokrew/contracts/entries';
import type { EventCursor } from '@mokrew/contracts/entries';
import { atomicWrite } from '@mokrew/storage';
import { palettes, terminalColor } from '@mokrew/workbench/theme/theme';
import { canAssociateWorkspace, errorText, providerModels, selectedModel, selectedProviderId, sessionPermissionMode } from '@mokrew/contracts/schema';
import type { ApprovalTarget, Model, PermissionMode, Resource, ResultView, Session, Thinking, ToolResult, WorkbenchRecord } from '@mokrew/contracts/schema';
import type { ProviderCatalog, ProviderPreset } from '@mokrew/contracts/model-providers';

import type { ConversationReference } from '@mokrew/contracts/references';
import { referenceLabel } from '@mokrew/contracts/references';

type Key = { name?: string; ctrl?: boolean; shift?: boolean; meta?: boolean; sequence?: string };
type Choice = { label: string; disabled?: boolean; use(): unknown | Promise<unknown> };
type Popup =
  | { kind: 'command'; input: string; caret: number; at: number; result?: string[]; page: number; error?: string }
  | { kind: 'menu'; items: Choice[]; at: number; caption?: string; anchor?: Rect }
  | { kind: 'value'; label: string; input: string; secret?: boolean; apply(value: string): unknown | Promise<unknown> }
  | { kind: 'result'; lines: string[]; page: number; filePage?: true; next?: () => Promise<void> };
type Draft = { text: string; references: ConversationReference[]; replace?: { turnId: string; requestId: string }; template?: string; requestId?: string };
type Preference = { layout: Layout; lang: Language; theme: 'dark' | 'light'; folds: string[];
  position?: Record<string, number>; home?: SessionHome; homePermissions?: Record<string, PermissionMode> };
type Row = { text: string; tone?: 'active' | 'muted' | 'error'; align?: 'right' };

const clean = (text: string) => text.replace(/\x1b\[[0-9;?]*[A-Za-z]/g, '').replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, '');
const cellWidth = (ch: string): number => /[\u1100-\u115f\u2e80-\ud7a3\uf900-\ufaff\uff01-\uff60\u{1f000}-\u{1faff}\u{20000}-\u{3ffff}]/u.test(ch) ? 2 : 1;
const textWidth = (text: string): number => Array.from(text).reduce((sum, character) => sum + cellWidth(character), 0);
function wrap(text: string, maximum: number): string[] {
  return clean(text).split('\n').flatMap(line => {
    const result = [];
    let part = ''; let used = 0;
    for (const ch of line) {
      const span = cellWidth(ch);
      if (used + span > maximum && part) { result.push(part); part = ''; used = 0 }
      part += ch; used += span;
    }
    result.push(part); return result;
  });
}

class Tui implements WorkbenchActions {
  private preference: Preference = { layout: initialLayout(), lang: 'zh-CN', theme: 'dark', folds: [] };
  private readonly drafts: Record<string, Draft> = {};
  private popup?: Popup;
  private treeFocus?: string;
  private scroll = 0;
  private editing = false;
  private terminal?: string;
  private terminalText = '';
  private status = '';
  private stopped = false;
  private readPending = false;
  private serial = Promise.resolve();
  private screen = '';
  private readonly lifetime = new AbortController();
  private pointerMenu?: { area: Rect; first: number; count: number; header: number };

  constructor(readonly client: Client, private data: Snapshot, readonly path: string, drafts: WorkbenchRecord[]) {
    for (const entry of drafts) {
      if (entry.kind !== 'composer') continue;
      const value = entry.value as Draft & { submission?: { requestId?: string } };
      this.drafts[entry.slot] = { ...value, requestId: value.requestId ?? value.submission?.requestId };
    }
    try {
      if (existsSync(path)) {
        const stored: Preference = JSON.parse(readFileSync(path, 'utf8'));
        if (validLayout(stored.layout) && (stored.theme === 'light' || stored.theme === 'dark')) this.preference = stored;
      }
    } catch { /* The default workbench remains available for invalid preferences. */ }
  }
  private get layout() { return this.preference.layout }
  private dock() { return this.layout.visible.find(item => item.id === this.layout.focus) ?? this.layout.visible[0] }
  private tab() { const dock = this.dock(); return dock?.tabs.find(tab => tabKey(tab) === dock.active) }
  currentSession(): string | undefined {
    return this.tab()?.type === 'session' ? this.tab()?.resource
      : this.layout.visible.flatMap(item => item.tabs).find(tab => tab.type === 'session' && tab.resource)?.resource;
  }
  snapshot(): Snapshot { return this.data }
  language(): Language { return this.preference.lang }
  private tr(key: Label, values?: Record<string, string | number>): string { return say(this.language(), key, values) }
  call = <T>(action: string, args?: Record<string, unknown>, signal?: AbortSignal) => this.client.call<T>(action, args, signal ?? this.lifetime.signal);
  private save(): void { atomicWrite(this.path, JSON.stringify(this.preference)) }
  private keepPosition(): void {
    const tab = this.tab();
    if (tab?.type === 'session' && tab.resource) (this.preference.position ??= {})[tab.resource] = this.scroll;
  }
  private setLayout(layout: Layout): void {
    const active = this.tab();
    this.keepPosition();
    this.preference.layout = layout;
    const tab = this.tab();
    if (tab && (!active || tab.type !== active.type || tab.resource !== active.resource)) {
      this.scroll = this.preference.position?.[tab.resource ?? ''] ?? this.preference.position?.[tabKey(tab)] ?? 0;
    }
    this.save();
  }
  private apply(action: DockAction): void { this.setLayout(changeLayout(this.layout, action)) }
  open(tab: Tab): void { this.apply({ type: 'open', tab }) }
  async session(id: string): Promise<void> {
    const lookup = () => this.data.sessions.find(item => item.id === id && !item.archive);
    let session = lookup();
    if (!session) { await this.refresh(); session = lookup() }
    if (!session) throw new Error(this.tr('sessionUnavailable'));
    this.setLayout(showSession(this.layout, session));
  }
  private menu(items: Choice[], options: { caption?: string; anchor?: Rect } = {}): void {
    this.popup = { kind: 'menu', items, at: Math.max(0, items.findIndex(item => !item.disabled)), ...options };
  }
  private ask(label: string, apply: (value: string) => unknown | Promise<unknown>, input = '', secret = false): void {
    this.popup = { kind: 'value', label, input, apply, secret };
  }
  private result(lines: string[]): void { this.popup = { kind: 'result', lines, page: 0 } }
  private async readFilePage(target: { path: string } | { resource: string },
    scope: { workspace?: string; session?: string }, cursor?: string, after?: () => Promise<void>): Promise<void> {
    const report = await this.call<ToolResult>('tool.invoke', { name: 'file_read', ...scope, input: { ...target, cursor } });
    if (!report.ok) throw new Error(report.text);
    const next = report.page?.nextCursor;
    this.popup = { kind: 'result', lines: report.text.split(/\r\n|\r|\n/u), page: 0, filePage: true,
      next: next ? () => this.readFilePage(target, scope, next, after) : after };
  }
  private async fileQuery(name: 'file_search' | 'file_list', input: Record<string, unknown>, workspace?: string, cursor?: string): Promise<void> {
    const result = await this.call<ToolResult>('tool.invoke', { workspace, name, input: { ...input, cursor } });
    if (!result.ok) throw new Error(result.text);
    const nextCursor = result.summary?.nextCursor;
    const next = typeof nextCursor === 'string' ? () => this.fileQuery(name, input, workspace, nextCursor) : undefined;
    if (result.detailResource) await this.readFilePage({ resource: result.detailResource }, { workspace }, undefined, next);
    else this.popup = { kind: 'result', lines: result.text.split('\n'), page: 0, filePage: true, next };
  }
  private openResult(view: ResultView, workspaceId?: string): void {
    this.open({ ...view, workspaceId: view.type === 'webpage' ? undefined : workspaceId });
  }
  private async resource(id: string, session?: Session): Promise<void> {
    const asset = await this.call<Resource & { path: string }>('resource.describe', { id });
    if (/\.(docx|xlsx|pptx|pdf)$/i.test(asset.name)) {
      const doc = await this.call<{ id: string; name: string }>('document.open',
        { resource: id, session: session?.id, workspace: session?.workspaceId });
      this.openResult({ type: 'document', resource: doc.id, name: doc.name }, session?.workspaceId);
    } else if (asset.mime.startsWith('text/') || asset.mime.split(';', 1)[0] === 'application/json') {
      await this.readFilePage({ resource: id }, { session: session?.id, workspace: session?.workspaceId ?? asset.workspaceId });
    } else this.result([asset.name, asset.mime, asset.path]);
  }
  private navigation(): void {
    this.menu(availableViews(this.data).map(view => { const tab = viewTab(view.id, this.language(), this.data.selectedWorkspaceId); return {
      label: tab.name, use: () => this.open(tab),
    } }));
  }
  restore(): void {
    this.menu(this.layout.folded.map(item => ({ label: item.tabs.map(tab => tabLabel(tab, this.language())).join(' · '),
      disabled: this.layout.visible.length >= 8, use: () => this.apply({ type: 'restore', dock: item.id }) })));
  }
  split(direction: Direction): void {
    const dock = this.dock(); if (!dock) throw new Error(this.tr('openDockFirst'));
    const options = new Map([...this.layout.visible.flatMap(item => item.tabs),
      ...availableViews(this.data).map(view => viewTab(view.id, this.language(), this.data.selectedWorkspaceId))]
      .filter(tab => dock.tabs.length > 1 || tabKey(tab) !== dock.active).map(tab => [tabKey(tab), tab]));
    this.menu([...options.values()].map(tab => ({ label: tabLabel(tab, this.language()), use: () => {
      this.ask(tabLabel(tab, this.language()) + ' · ' + this.tr('dockRatio'), value => {
        const ratio = Number(value) / 100;
        if (!Number.isFinite(ratio) || ratio < 0.1 || ratio > 0.9) throw new Error('10–90%');
        this.apply({ type: 'split', target: dock.id, direction, tab, ratio });
      }, '50');
    } })));
  }
  private resize(direction: 'right' | 'down'): void {
    const dock = this.dock();
    if (!dock) return;
    this.ask(this.tr('dockResize') + ' · ' + this.tr(direction) + ' (%)', value => {
      const delta = Number(value) * 100;
      if (!Number.isFinite(delta)) throw new Error(this.tr('dockResize'));
      const folded = docksBelowThreshold(this.layout, dock, direction, delta, 300);
      if (!folded.length) {
        this.apply({ type: 'resize', dock: dock.id, direction, delta, minimum: 750 });
        return;
      }
      this.menu([
        { label: this.tr('foldPreview') + ' · ' + folded.map(item => item.tabs.map(tab => tabLabel(tab, this.language())).join(' · ')).join(' / '),
          use: () => this.apply({ type: 'fold', dock: folded[0]!.id, also: folded.slice(1).map(item => item.id) }) },
        { label: this.tr('cancel'), use: () => {} },
      ]);
    }, '5');
  }
  private dockMenu(): void {
    const dock = this.dock(); if (!dock) { this.navigation(); return }
    this.menu([
      ...dock.tabs.map(tab => ({ label: tabLabel(tab, this.language()), use: () => this.apply({ type: 'focus', dock: dock.id, tab: tabKey(tab) }) })),
      ...(['left', 'right', 'up', 'down'] as const).map(direction => ({ label: this.tr(direction), use: () => this.split(direction) })),
      ...(['right', 'down'] as const).map(direction => ({ label: this.tr('dockResize') + ' · ' + this.tr(direction), use: () => this.resize(direction) })),
      ...this.layout.visible.filter(item => item !== dock).map(item => ({
        label: '→ ' + item.tabs.find(tab => tabKey(tab) === item.active)?.name,
        use: () => this.apply({ type: 'move', source: dock.id, target: item.id, tab: dock.active }),
      })),
      ...([1, 2, 4, 8] as const).map(count => ({ label: count + ' Dock', use: () => this.apply({ type: 'preset', count }) })),
      { label: this.tr('maximize'), use: () => this.apply({ type: 'maximize', dock: dock.id }) },
      { label: this.tr('fold'), use: () => this.apply({ type: 'fold', dock: dock.id }) },
      { label: this.tr('restore'), use: () => this.restore() },
      { label: this.tr('close'), use: () => this.apply({ type: 'close', dock: dock.id, tab: dock.active }) },
    ]);
  }
  private tree(): SessionTreeRow[] {
    return sessionTreeRows(this.data.workspaces, this.data.sessions, new Set(this.preference.folds), this.data.defaultWorkspaceId);
  }
  private treeIndex(rows: SessionTreeRow[]): number {
    return Math.max(0, rows.findIndex(item => item.key === this.treeFocus));
  }
  private foldTreeRow(key: string, folded: boolean): void {
    if (folded === this.preference.folds.includes(key)) return;
    this.preference.folds = folded ? [...this.preference.folds, key] : this.preference.folds.filter(item => item !== key);
    this.save();
  }
  private async openTreeRow(row: SessionTreeRow): Promise<void> {
    if (row.kind === 'session') await this.session(row.session.id);
    else this.foldTreeRow(row.key, !this.preference.folds.includes(row.key));
  }
  private treeTools(): Choice[] {
    return [
      { label: '+ ' + this.tr('addWorkspace'), use: () => this.ask(this.tr('path'), async path => {
        const item = await this.call<{ id: string }>('workspace.add', { path });
        await this.call('workspace.select', { id: item.id });
        this.treeFocus = 'workspace:' + item.id;
      }) },
      { label: this.tr('archive'), use: () => this.archived() },
    ];
  }
  private home(): SessionHome {
    const home = this.preference.home;
    return { workspace: home?.workspace ?? this.data.defaultWorkspaceId };
  }
  newSession(home: SessionHome = {}): void {
    this.preference.home = home;
    const dock = this.layout.visible.find(item => item.tabs.some(tab => tab.type === 'session'));
    this.apply({ type: 'open', tab: viewTab('session', this.language()), dock: dock?.id, placement: dock ? undefined : 'default' });
    this.editing = false;
  }
  private chooseTemplate(): void {
    const apply = (template?: string) => {
      const draft = this.draft();
      draft.template = template;
      delete draft.requestId;
      return this.saveDraft();
    };
    this.menu([
      { label: this.tr('defaultSystemPrompt'), use: () => apply() },
      ...this.data.templates.map(template => ({ label: template.category + ' · ' + template.name, use: () => apply(template.id) })),
    ], { caption: this.tr('template') });
  }
  private treeActions(row: SessionTreeRow, anchor?: Rect): void {
    if (row.kind === 'session') { this.sessionActions(row.session, anchor); return }
    const workspace = row.workspace;
    const items: Choice[] = [
      { label: this.tr('newSession'), use: () => this.newSession({ workspace: workspace?.id }) },
    ];
    if (workspace) items.push(
      { label: this.tr('useToolWorkspace'), disabled: workspace.id === this.data.selectedWorkspaceId,
        use: () => this.call('workspace.select', { id: workspace.id }) },
    );
    if (workspace && workspace.id !== this.data.defaultWorkspaceId) items.push(
      { label: this.tr('removeWorkspace'), use: () => this.menu([
        { label: this.tr('removeWorkspace') + ' ' + workspace.name, use: () => this.call('workspace.delete', { id: workspace.id }) },
        { label: this.tr('cancel'), use: () => {} },
      ], { anchor }) },
    );
    this.menu(items, { caption: workspace?.name ?? this.tr('unassignedWorkspace'), anchor });
  }
  private sessionActions(session: Session, anchor?: Rect): void {
    this.menu([
      { label: this.tr('open'), use: () => this.session(session.id) },
      { label: this.tr('rename'), use: () => this.ask(this.tr('name'), name => this.call('session.rename', { id: session.id, name }), session.name) },
      ...(canAssociateWorkspace(session) ? [{ label: this.tr('associateWorkspace'), use: () => this.menu(this.data.workspaces
        .filter(item => item.id !== session.workspaceId)
        .map(item => ({ label: item.name, use: () => this.call('session.associate', { id: session.id, workspace: item.id }) }))) }] : []),
      { label: this.tr('stop'), disabled: !session.activeTurnId, use: () => this.call('session.stop', { id: session.id }) },
      { label: this.tr('archive'), use: () => this.call('session.archive.add', { id: session.id }) },
    ], { caption: session.name, anchor });
  }
  private modelMenu(): void {
    const session = this.currentSession();
    const provider = this.data.providers.find(item => item.id === selectedProviderId(this.data));
    if (!provider) { this.connectedProviderMenu(); return }
    this.menu(providerModels(provider).map(model => ({
      label: model.label, use: () => this.modelThinking(provider.id, model, session),
    })), { caption: provider.name });
  }
  private async modelThinking(provider: string, model: Model, session?: string): Promise<void> {
    const saved = selectedModel(this.data, this.data.sessions.find(item => item.id === session)?.model);
    const current = saved?.providerId === provider && saved.modelId === model.id ? saved.thinking : undefined;
    const apply = (thinking?: Thinking) => this.call('model.use', { provider, modelId: model.id, session, thinking, currentProvider: true });
    await apply(current);
    const options = thinkingChoices(model.thinking);
    if (options.length > 1) this.menu(options.map(option => ({ label: option.label, use: () => apply(option.thinking) })));
  }
  private connectedProviderMenu(): void {
    const active = selectedProviderId(this.data);
    const entries = this.data.providers.map(provider => ({
      label: provider.name + (provider.id === active ? ' · ' + this.tr('activeProvider') : ''),
      use: () => this.call('provider.use', { id: provider.id }),
    }));
    this.menu(entries, { caption: this.tr('connectedProviders') });
  }
  private async builtinProviderMenu(): Promise<void> {
    const { presets } = await this.call<ProviderCatalog>('provider.catalog', {});
    const connected = new Set(this.data.providers.map(provider => provider.presetId));
    this.menu(presets.filter(preset => !connected.has(preset.id))
      .map(preset => ({ label: preset.name, use: () => this.configureBuiltin(preset) })), { caption: this.tr('unconnectedProviders') });
  }
  private configureBuiltin(preset: ProviderPreset): void {
    const configure = (url?: string) => {
      const save = (modelId?: string) => this.ask(this.tr('apiKey') + ' · ' + this.tr('keyOptional'),
        key => this.call('provider.set', { presetId: preset.id, url, modelId, key }), '', true);
      if (preset.models.length) save();
      else this.ask(this.tr('modelId'), save);
    };
    if (preset.url) configure();
    else this.ask(this.tr('apiUrl'), configure);
  }
  private async configureCustomProvider(): Promise<void> {
    const { protocols } = await this.call<ProviderCatalog>('provider.catalog', {});
    this.ask(this.tr('name'), name => this.menu(protocols.map(({ id, name: protocolName }) => ({
      label: protocolName, use: () => this.ask(this.tr('apiUrl'), url => this.ask(this.tr('modelId'), modelId =>
        this.ask(this.tr('apiKey') + ' · ' + this.tr('keyOptional'), key =>
          this.call('provider.set', { name, protocol: id, url, modelId, key }), '', true))),
    })), { caption: this.tr('chooseProtocol') }));
  }
  private draftKey(tab = this.tab()): string { return tab?.resource ?? sessionDraftKey(this.home(), this.data.defaultWorkspaceId) }
  private draft(): Draft { return this.drafts[this.draftKey()] ??= { text: '', references: [] } }
  private saveDraft(): Promise<WorkbenchRecord> {
    const session = this.tab()?.resource;
    const workspace = session ? undefined : this.home().workspace;
    return this.call('workbench.save', { kind: 'composer', slot: this.draftKey(), session, workspace, value: this.draft() });
  }
  private waitingTurn(session?: Session) {
    return session?.turns.find(turn => turn.id === session.activeTurnId && turn.status === 'waiting');
  }
  private approvalMenu(session: Session): void {
    const turn = this.waitingTurn(session);
    if (!turn) return;
    const call = turn.steps.flatMap(step => step.kind === 'assistant' ? step.tools : []).find(tool => tool.state === 'permission');
    const request = call?.authorization;
    if (!call || !request || !('targets' in request)) return;
    this.editing = false;
    const caption = this.tr(request.once ? 'confirmSessionStop' : 'approvalRequired') + ' · ' + call.name;
    const decision = (value: 'allow' | 'deny', target?: ApprovalTarget['kind'], scope?: 'session' | 'workspace') => this.call(
      'approval.resolve', { sessionId: session.id, turnId: turn.id, callId: call.id, approvalId: request.id, decision: value, target, scope });
    const display = (targets: ApprovalTarget[]): string[] => targets.map(target => target.label ?? target.value);
    const details = (targets: ApprovalTarget[]) => () => this.result([
      caption, ...display(targets), '', ...JSON.stringify(call.input, null, 2).split('\n'),
    ]);
    if (request.once) {
      this.menu([
        ...display(request.targets).map(label => ({ label, disabled: true, use() {} })),
        { label: this.tr('confirmStopAction'), use: () => decision('allow') },
        { label: this.tr('approvalReject'), use: () => decision('deny') },
      ], { caption });
      return;
    }
    const chooseScope = (target: ApprovalTarget['kind']) => {
      const targets = target === 'directory' ? request.directoryTargets ?? request.targets : request.targets;
      this.menu([
        ...display(targets).map(label => ({ label, disabled: true, use() {} })),
        { label: this.tr('approvalAllow') + ' · ' + this.tr('approvalScopeSession'), use: () => decision('allow', target, 'session') },
        ...(this.data.workspaces.some(workspace => workspace.id === session.workspaceId) ? [{
          label: this.tr('approvalAllow') + ' · ' + this.tr('approvalScopeWorkspace'), use: () => decision('allow', target, 'workspace'),
        }] : []),
        { label: this.tr('approvalCommandDetails'), use: details(targets) },
      ], { caption });
    };
    const file = request.targets.some(target => target.kind === 'file');
    const directory = request.targets.some(target => target.kind !== 'operation');
    this.menu([
      ...display(request.targets).map(label => ({ label, disabled: true, use() {} })),
      ...(file ? [{ label: this.tr('approvalTargetFile'), use: () => chooseScope('file') }] : []),
      ...(directory ? [{ label: this.tr('approvalTargetDirectory'), use: () => chooseScope('directory') }] : [
        { label: this.tr('approvalTargetOperation'), use: () => chooseScope('operation') },
      ]),
      { label: this.tr('approvalCommandDetails'), use: details(request.targets) },
      { label: this.tr('approvalReject'), use: () => decision('deny') },
    ], { caption });
  }
  private permissionMenu(tab: Tab): void {
    const key = this.draftKey(tab);
    const id = tab.resource;
    const session = this.data.sessions.find(item => item.id === id);
    if (session && this.waitingTurn(session)) { this.approvalMenu(session); return }
    this.menu((['read-only', 'approval', 'full'] as const).map(mode => ({
      label: this.permissionLabel(mode),
      use: async () => {
        if (id) {
          await this.call('session.permissionMode', { id, mode });
          await this.refresh();
        } else {
          (this.preference.homePermissions ??= {})[key] = mode;
          this.save();
        }
      },
    })), { caption: this.tr('permissionMode') });
  }
  private permissionLabel(mode: PermissionMode): string {
    return this.tr(mode === 'full' ? 'permissionFull' : mode === 'approval' ? 'permissionApproval' : 'permissionReadOnly');
  }
  private composerPermission(tab: Tab): PermissionMode {
    if (tab.resource) return sessionPermissionMode(this.data.sessions.find(item => item.id === tab.resource) ?? {});
    return this.preference.homePermissions?.[this.draftKey(tab)] ?? 'read-only';
  }
  private async send(steer = false): Promise<void> {
    const input = this.draft();
    const id = this.tab()?.resource;
    const key = this.draftKey();
    const home = id ? undefined : this.home();
    const prior = this.data.sessions.find(item => item.id === id);
    if (this.waitingTurn(prior)) throw new Error(this.tr('approvalSwitchToResolve'));
    if (!input.text.trim() && !input.references.length) return;
    if (home) {
      input.requestId ??= randomUUID();
    }
    const saved = await this.saveDraft();
    const reply = await this.call<{ sessionId: string }>('message.send', {
      composer: { key: saved.key, revision: saved.revision },
      session: id, ...home, language: home ? this.language() : undefined, template: home ? input.template : undefined,
      permissionMode: home ? this.preference.homePermissions?.[key] : undefined,
      text: input.text, references: input.references, requestId: home ? input.requestId : randomUUID(),
      mode: steer ? 'steer' : input.replace ? 'replace' : 'send', turnId: steer ? prior?.activeTurnId : undefined,
      expectedTurnId: input.replace?.turnId, expectedInputId: input.replace?.requestId,
    });
    delete this.drafts[key]; this.save(); this.editing = false; this.scroll = 0;
    await this.refresh();
    if (!id) {
      const session = this.data.sessions.find(item => item.id === reply.sessionId);
      if (session?.workspaceId) this.foldTreeRow('workspace:' + session.workspaceId, false);
      if (session?.parentId) this.foldTreeRow(session.parentId, false);
      delete this.preference.home;
      this.treeFocus = reply.sessionId;
      await this.session(reply.sessionId);
    }
  }
  private references(): void {
    const input = this.draft();
    const session = this.tab()?.resource;
    const workspace = session ? undefined : this.home().workspace;
    const add = () => this.ask(this.tr('path'), async path => {
      const reply = await this.call<ToolResult>('tool.invoke', { name: 'file_inspect', session, workspace, input: { path } });
      if (!reply.ok) throw new Error(reply.text);
      const file = reply.value as { path: string; name: string; kind: string };
      input.references.push({ kind: file.kind === 'directory' ? 'directory' : 'file', path: file.path, name: file.name });
      delete input.requestId;
      await this.saveDraft();
    });
    this.menu([
      { label: '+ ' + this.tr('attach'), use: add },
      ...input.references.map((ref, index) => ({
        label: this.tr('close') + ' · ' + referenceLabel(ref),
        use: () => { input.references.splice(index, 1); delete input.requestId; return this.saveDraft() },
      })),
    ]);
  }
  private archived(): void {
    this.menu(this.data.sessions.filter(item => item.archive).map(item => ({ label: item.name, use: () => this.menu([
      { label: this.tr('open'), use: () => this.result(item.turns.flatMap(turn =>
        [turn.input.text, ...turn.steps.map(step => step.kind === 'assistant' ? step.text : step.input.text)])) },
      { label: this.tr('restore'), use: async () => { await this.call('session.archive.restore', { id: item.id }); await this.session(item.id) } },
      { label: this.tr('delete'), use: () => this.menu([{ label: this.tr('delete') + ' ' + item.name,
        use: () => this.call('session.archive.delete', { id: item.id }) }, { label: this.tr('cancel'), use: () => {} }]) },
    ]) })));
  }
  private async activate(): Promise<void> {
    const tab = this.tab(); if (!tab) return;
    const workspace = tab.workspaceId ?? this.data.selectedWorkspaceId;
    if (tab.type === 'settings') this.menu([
      { label: this.tr(this.preference.theme === 'dark' ? 'light' : 'dark'), use: () => { this.preference.theme = this.preference.theme === 'dark' ? 'light' : 'dark'; this.save() } },
      { label: this.tr('language'), use: () => this.menu(languages().map(item => ({
        label: item.name, use: () => { this.preference.lang = item.code; this.save() },
      }))) },
      { label: this.tr('connectedProviders'), use: () => this.connectedProviderMenu() },
      { label: this.tr('unconnectedProviders'), use: () => this.builtinProviderMenu() },
      { label: this.tr('addCustomProvider'), use: () => this.configureCustomProvider() },
      { label: this.tr('chooseModel'), use: () => this.modelMenu() },
      { label: this.tr('manualModel'), disabled: !selectedProviderId(this.data), use: () => this.ask(this.tr('modelId'), modelId =>
        this.call('model.add', { provider: selectedProviderId(this.data), modelId })) },
      { label: this.tr('template'), use: () => this.open(viewTab('templates', this.language())) },
      { label: this.tr('skills'), use: () => this.open(viewTab('skills', this.language())) },
      ...(this.data.extensions.entries.length ? [{ label: this.tr('extensions'), use: () => this.menu(
        this.data.extensions.entries.flatMap(growth => growth.views.map(view => ({
          label: view.label, use: async () => {
            const result = await this.call('growth.invoke', { growth: growth.id, action: view.id });
            this.result((typeof result === 'string' ? result : JSON.stringify(result, null, 2) ?? '').split('\n'));
          },
        }))),
      ) }] : []),
    ]);
    else if (tab.type === 'templates') {
      const edit = (template?: import('@mokrew/contracts/schema').Template) => {
        this.ask(this.tr('name'), name => this.ask(this.tr('templateCategory'), category =>
          this.ask(this.tr('purpose'), purpose => this.ask(this.tr('templateTagsInput'), tags => this.ask(this.tr('systemPrompt'),
            body => this.call('template.save', { id: template?.id ?? randomUUID(), name, category: category || undefined, purpose,
              tags: tags.split(/[,，]/u).map(tag => tag.trim()).filter(Boolean), body }), template?.body),
          template?.tags.join(', ')), template?.purpose), template?.category), template?.name);
      };
      const read = (id: string) => this.call<import('@mokrew/contracts/schema').Template>('template.show', { id });
      this.menu([
        { label: '+ ' + this.tr('template'), use: () => edit() },
        ...this.data.templates.map(template => ({ label: template.name + ' · ' + template.purpose, use: () => this.menu([
          { label: this.tr('read'), use: async () => this.result((await read(template.id)).body.split('\n')) },
          { label: this.tr('edit'), use: async () => edit(await read(template.id)) },
          { label: this.tr('delete'), use: () => this.call('template.remove', { id: template.id }) },
        ]) })),
      ]);
    } else if (tab.type === 'skills') {
      const skills = await this.call<{ id: string; name: string; scope: string; path: string }[]>('skill.list', { scope: 'global' });
      this.menu(skills.map(skill => ({ label: skill.name + ' · ' + skill.scope, use: async () => {
        const result = await this.call<{ body: string }>('skill.show', { id: skill.id, scope: 'global' });
        this.result([skill.path, ...result.body.split('\n')]);
      } })));
    } else if (tab.type === 'files' || tab.type === 'search') {
      const search = tab.type === 'search';
      this.ask(this.tr(search ? 'search' : 'path'), value => search
        ? this.fileQuery('file_search', { path: '.', query: value }, workspace)
        : this.fileQuery('file_list', { path: value || '.' }, workspace), search ? '' : '.');
    } else if (tab.type === 'terminal') {
      const item = this.data.terminals.findLast(value => !value.sessionId && !value.homeWorkspaceId && value.workspaceId === workspace && value.active)
        ?? await this.call<{ id: string }>('terminal.start', { workspace });
      this.terminal = item.id;
    } else if (tab.type === 'browser') {
      const view = (page: { id: string; title: string; url: string }) => this.open({
        type: 'webpage', name: page.title || page.url, resource: page.id,
      });
      this.menu([
        { label: this.tr('open'), use: () => this.ask(this.tr('url'), async url => {
          view(await this.call('browser.open', { url: url || undefined }));
        }) },
        ...this.data.browser.filter(page => !page.sessionId && !page.homeWorkspaceId).map(page => ({ label: page.title || page.url, use: () => view(page) })),
      ]);
    } else if (tab.type === 'webpage' && tab.resource) {
      const id = tab.resource;
      this.menu([
        { label: this.tr('read'), use: async () => {
          const page = await this.call<{ text: string }>('browser.read', { id }); this.result(page.text.split('\n'));
        } },
        { label: this.tr('open'), use: () => this.ask(this.tr('url'), url => this.call('browser.navigate', { id, url })) },
        { label: this.tr('pageInput'), use: () => this.ask(this.tr('text'), text => this.call('browser.type', { id, text })) },
        { label: this.tr('downloadLink'), use: () => this.ask(this.tr('url'), async url => {
          const asset = await this.call<{ id: string; name: string }>('browser.download', { id, url, workspace });
          const info = await this.call<{ path: string }>('resource.describe', { id: asset.id });
          this.result([asset.name, info.path]);
        }) },
        { label: this.tr('close'), use: () => this.call('browser.close', { id }) },
      ]);
    } else if (tab.type === 'file' && tab.resource) {
      await this.readFilePage({ path: tab.resource }, { workspace });
    } else if (tab.type === 'document' && tab.resource) {
      const reply = await this.call<{ content: Record<string, unknown> }>('document.preview', {
        id: tab.resource, workspace, page: 1,
      });
      const content = reply.content;
      const summary = content.kind === 'pdf-preview'
        ? (content.pages as { textItems?: { text: string }[] }[]).flatMap(page => (page.textItems ?? []).map(item => item.text))
        : JSON.stringify(content, null, 2).split('\n');
      this.result(summary);
    }
  }

  private async popupKey(text: string, key: Key): Promise<void> {
    const popup = this.popup!;
    if (key.name === 'escape') { this.popup = undefined; return }
    if (popup.kind === 'menu') {
      if (key.name === 'up' || key.name === 'down') {
        const step = key.name === 'up' ? -1 : 1;
        for (let index = popup.at + step; index >= 0 && index < popup.items.length; index += step) {
          if (!popup.items[index]!.disabled) { popup.at = index; break }
        }
      }
      if (key.name === 'return') {
        const choice = popup.items[popup.at];
        if (choice && !choice.disabled) { this.popup = undefined; await choice.use() }
      }
      return;
    }
    if (popup.kind === 'value') {
      if (key.name === 'return') { this.popup = undefined; await popup.apply(popup.input) }
      else if (key.name === 'backspace') popup.input = Array.from(popup.input).slice(0, -1).join('');
      else if (text && !key.ctrl && !key.meta) popup.input += clean(text);
      return;
    }
    if (popup.kind === 'result' || popup.result) {
      if (popup.kind === 'result' && key.name === 'return' && popup.next) { await popup.next(); return }
      if (key.name === 'pageup') popup.page = Math.max(0, popup.page - 1);
      else if (key.name === 'pagedown') popup.page += 1;
      if (popup.kind === 'result' || !text || key.ctrl) return;
      popup.result = undefined; popup.page = 0;
    }
    const list = paletteCandidates(popup.input, this);
    switch (key.name) {
      case 'up': popup.at = Math.max(0, popup.at - 1); break;
      case 'down': popup.at = Math.max(0, Math.min(list.length - 1, popup.at + 1)); break;
      case 'left': popup.caret = Math.max(0, popup.caret - 1); break;
      case 'right': popup.caret = Math.min(popup.input.length, popup.caret + 1); break;
      case 'tab': {
        const entry = list[popup.at];
        if (entry) { popup.input = entry.insert; popup.caret = popup.input.length; popup.at = 0 }
        break;
      }
      case 'backspace':
        if (popup.caret) { popup.input = popup.input.slice(0, popup.caret - 1) + popup.input.slice(popup.caret--); popup.at = 0 }
        break;
      case 'return':
        try {
          const output = await runPalette(popup.input, this);
          if (this.popup === popup) { if (output) popup.result = output; else this.popup = undefined }
        } catch (error) { popup.error = errorText(error) }
        break;
      default:
        if (text && !key.ctrl && !key.meta) {
          const value = clean(text);
          popup.input = popup.input.slice(0, popup.caret) + value + popup.input.slice(popup.caret);
          popup.caret += value.length; popup.at = 0; popup.error = undefined;
        }
    }
  }

  private async keypress(text: string, key: Key): Promise<void> {
    if (key.ctrl && key.name === 'c' && !this.terminal) { this.stopped = true; return }
    if (this.popup) { await this.popupKey(text, key); return }
    if (this.terminal) {
      if (text === '\x1d' || key.sequence === '\x1d') this.terminal = undefined;
      else if (key.sequence || text) await this.call('terminal.write', { id: this.terminal, input: key.sequence || text });
      return;
    }
    const name = key.name;
    const tab = this.tab();
    if (name === 'f5' && tab?.type === 'session') { this.permissionMenu(tab); return }
    const session = tab?.type === 'session' ? this.data.sessions.find(item => item.id === tab.resource) : undefined;
    const waiting = this.waitingTurn(session);
    if (waiting) this.editing = false;
    if (this.editing) {
      if (name === 'escape') this.editing = false;
      else if (name === 'f6') await this.send(true);
      else if (name === 'return' && !key.shift && !key.meta && text !== '\n') await this.send();
      else {
        const draft = this.draft();
        const before = draft.text;
        if (name === 'backspace') draft.text = Array.from(draft.text).slice(0, -1).join('');
        else if (name === 'return' || text === '\n') draft.text += '\n';
        else if (text && !key.ctrl && !key.meta) draft.text += clean(text);
        if (draft.text !== before) { delete draft.requestId; await this.saveDraft() }
      }
      return;
    }
    if (text === ':') { this.popup = { kind: 'command', input: '', caret: 0, at: 0, page: 0 }; return }
    if (text.charCodeAt(0) === 96 || text === '~') { this.navigation(); return }
    if (name === 'f2') { this.dockMenu(); return }
    if (name === 'f4') { this.modelMenu(); return }
    if (name === 'tab') {
      const total = this.layout.visible.length;
      const position = this.layout.visible.findIndex(item => item.id === this.layout.focus);
      const next = this.layout.visible[(position + total + (key.shift ? -1 : 1)) % total];
      if (next) this.apply({ type: 'focus', dock: next.id });
      return;
    }
    if (text === 'n' && tab?.type !== 'sessions') { await this.newSession(); return }
    if (tab?.type === 'sessions') {
      const items = this.tree();
      const index = this.treeIndex(items);
      const row = items[index];
      if (name === 'up' || name === 'down') {
        this.treeFocus = items[Math.max(0, Math.min(items.length - 1, index + (name === 'up' ? -1 : 1)))]?.key;
      } else if (text === '+' || text === 'a') await this.treeTools()[text === '+' ? 0 : 1]!.use();
      else if (row) {
        if (name === 'return') await this.openTreeRow(row);
        else if (name === 'f10') this.treeActions(row);
        else if (text === 'n') await this.newSession(row.kind === 'workspace' ? { workspace: row.workspace?.id }
          : { workspace: row.session.workspaceId });
        else if (row.expandable && (name === 'left' || name === 'right')) this.foldTreeRow(row.key, name === 'left');
      }
    } else if (tab?.type === 'session') {
      if (name === 'return' || text === 'i') {
        if (session && waiting) this.approvalMenu(session);
        else this.editing = true;
      }
      else if (text === 't' && !session) this.chooseTemplate();
      else if (name === 'pageup' || name === 'pagedown') {
        this.scroll = Math.max(0, this.scroll + (name === 'pageup' ? 8 : -8));
        this.keepPosition(); this.save();
      }
      else if (text === 's' && session) await this.call('session.stop', { id: session.id });
      else if (text === 'e' && session && !waiting) {
        const round = session.turns.findLast(item => item.input.source.kind === 'user');
        if (round) {
          this.drafts[session.id] = { text: round.input.text, references: round.input.references, replace: { turnId: round.id, requestId: round.input.requestId } };
          this.editing = true; await this.saveDraft();
        }
      } else if (text === 'q' && session?.queue.length) this.result(session.queue.flatMap((entry, index) =>
        (String(index + 1) + ' · ' + entry.text).split('\n')));
      else if (text === 'o' && session) this.menu(session.turns.flatMap(turn => turn.steps.flatMap(step => step.kind === 'assistant'
        ? step.tools.map(call => ({ label: call.name + ' · ' + call.state, use: () => this.menu([
          { label: this.tr('toolDetails'), use: () => this.result([JSON.stringify(call.input), ...(call.result?.text.split('\n') ?? [])]) },
          ...(call.result?.views ?? []).map(view => ({ label: view.name, use: () => this.openResult(view, session.workspaceId) })),
          ...(call.result?.resources ?? []).map(id => ({ label: this.data.resources.find(item => item.id === id)?.name ?? id,
            use: () => this.resource(id, session) })),
        ]) })) : [])));
      else if (name === 'f3' && !waiting) this.references();
    } else if (name === 'return') await this.activate();
  }
  private async pointer(button: number, x: number, y: number): Promise<void> {
    if (this.terminal || (button & 32) !== 0) return;
    const popup = this.popup;
    const hit = this.pointerMenu;
    if (popup && hit) {
      const { area } = hit;
      if (x < area.x || x >= area.x + area.width || y < area.y || y >= area.y + area.height) {
        this.popup = undefined;
      } else if (popup.kind === 'menu' && y > area.y + hit.header && y <= area.y + hit.header + hit.count) {
        popup.at = hit.first + y - area.y - hit.header - 1;
        await this.popupKey('', { name: 'return' });
      } else if ((button & 64) !== 0 && (popup.kind === 'result' || popup.kind === 'command')) {
        await this.popupKey('', { name: (button & 1) === 0 ? 'pageup' : 'pagedown' });
      }
      return;
    }
    const columns = Math.max(12, process.stdout.columns ?? 80);
    const rows = Math.max(5, process.stdout.rows ?? 24);
    const deck = rows - 1;
    for (const dock of visibleDocks(this.layout, columns < 55 || rows < 14)) {
      const startX = Math.floor(dock.rect.x / extent * columns);
      const endX = Math.floor((dock.rect.x + dock.rect.width) / extent * columns);
      const startY = Math.floor(dock.rect.y / extent * deck);
      const endY = Math.floor((dock.rect.y + dock.rect.height) / extent * deck);
      if (x < startX || x >= endX || y < startY || y >= endY) continue;
      this.apply({ type: 'focus', dock: dock.id });
      if (y === startY) {
        if ((button & 3) === 2) { this.dockMenu(); return }
        let position = startX + 1;
        for (const tab of dock.tabs) {
          const width = textWidth(tabLabel(tab, this.language())) + (tabKey(tab) === dock.active ? 4 : 2);
          if (x < position + width) { this.apply({ type: 'focus', dock: dock.id, tab: tabKey(tab) }); return }
          position += width;
        }
        this.dockMenu();
      } else if (this.tab()?.type === 'sessions') {
        const items = this.tree();
        const index = this.treeIndex(items);
        if ((button & 64) !== 0) {
          this.treeFocus = items[Math.max(0, Math.min(items.length - 1, index + ((button & 1) ? 3 : -3)))]?.key;
        } else if (y === startY + 1) {
          let left = startX + 1;
          for (const tool of this.treeTools()) {
            const right = left + textWidth(tool.label);
            if (x >= left && x < right) { await tool.use(); break }
            left = right + 2;
          }
        } else {
          const first = Math.max(0, index - (endY - startY - 2) + 1);
          const entry = items[first + y - startY - 2];
          if (entry) {
            this.treeFocus = entry.key;
            if ((button & 3) === 2) this.treeActions(entry, { x, y, width: 0, height: 0 });
            else await this.openTreeRow(entry);
          }
        }
      } else if (this.tab()?.type === 'session') {
        if ((button & 64) !== 0) {
          this.scroll = Math.max(0, this.scroll + ((button & 1) ? -3 : 3)); this.keepPosition(); this.save();
        }
        else if (y >= endY - 2) {
          const session = this.data.sessions.find(item => item.id === this.tab()?.resource);
          if (session && this.waitingTurn(session)) this.approvalMenu(session);
          else this.editing = true;
        }
      } else if ((button & 64) === 0) await this.activate();
      return;
    }
  }

  private pane(tab: Tab, width: number, height: number): Row[] {
    if (tab.type === 'sessions') {
      const rows = this.tree();
      const focus = this.treeIndex(rows);
      const capacity = Math.max(0, height - 1);
      const head = Math.max(0, focus - capacity + 1);
      const tools = { text: this.treeTools().map(item => item.label).join('  '), tone: 'muted' as const };
      return [tools, ...rows.slice(head, head + capacity).map((row, index): Row => {
        const session = row.kind === 'session' ? row.session : undefined;
        const name = row.kind === 'workspace' ? row.workspace?.name ?? this.tr('unassignedWorkspace') : row.session.name;
        const status = session?.turns.find(turn => turn.id === session.activeTurnId)?.status;
        const arrow = row.expandable ? this.preference.folds.includes(row.key) ? '▸ ' : '▾ ' : '  ';
        const selected = session && this.layout.visible.some(dock => dock.tabs.some(item => item.type === 'session'
          && item.resource === session.id && tabKey(item) === dock.active));
        return {
          text: (selected ? '• ' : '  ') + ' '.repeat(row.depth * 2) + arrow + name
            + (status ? ' · ' + this.tr(status === 'waiting' ? 'approvalWaiting' : 'running') : ''),
          tone: head + index === focus ? 'active' : undefined,
        };
      })];
    }
    if (tab.type === 'terminal') return this.terminalText.split('\n').slice(-height).map(text => ({ text }));
    if (tab.type !== 'session') return [{ text: tab.name }];
    const session = this.data.sessions.find(item => item.id === tab.resource);
    const output: Row[] = [];
    const append = (text: string, tone?: Row['tone'], align?: Row['align']) => output.push(
      ...wrap(text, Math.max(5, width)).map(text => ({ text, tone, align })));
    const inputLine = (value: { text: string; references: ConversationReference[] }) => value.text
      + value.references.map(ref => '\n' + referenceLabel(ref)).join('');
    for (const turn of session?.turns ?? []) {
      append(inputLine(turn.input), 'active', 'right');
      for (const step of turn.steps) {
        if (step.kind === 'supplement') append(inputLine(step.input) + ' · ' + this.tr('included'), 'active', 'right');
        else {
          if (step.text) append(step.text);
          for (const tool of step.tools) {
            const state = this.tr(tool.uncertainty ? 'uncertain' : tool.state === 'running' ? 'running'
              : tool.state === 'permission' ? 'approvalWaiting' : tool.state === 'pending' ? 'pending' : tool.result?.ok ? 'completed' : 'failed');
            const target = tool.input.path ?? tool.input.url ?? tool.input.id;
            append('  ' + [tool.name, typeof target === 'string' ? target : '', state].filter(Boolean).join(' · '), 'muted');
            const progress = session && this.data.terminalStreams[session.id];
            if (tool.state === 'running' && progress && progress.callId === tool.id && progress.turnId === turn.id) {
              append(progress.text.split('\n').slice(-3).join('\n'), 'muted');
            }
          }
        }
      }
      for (const input of turn.supplements) append(inputLine(input) + ' · ' + this.tr('received'), 'muted', 'right');
      for (const input of turn.cancelledSupplements) append(inputLine(input) + ' · ' + this.tr('replaceInterrupted'), 'muted', 'right');
      if (turn.error) append(turn.error, 'error');
    }
    const visible = session ? this.data.streams[session.id]?.text : undefined;
    if (visible) append(visible);
    const draft = this.drafts[this.draftKey(tab)];
    const waiting = this.waitingTurn(session);
    const composer = wrap('› ' + (draft?.text ?? ''), Math.max(5, width)).slice(-Math.max(1, Math.floor(height / 3)))
      .map(text => ({ text, tone: waiting ? 'muted' as const : this.editing ? 'active' as const : undefined }));
    const model = selectedModel(this.data, session?.model)?.modelId ?? this.tr('chooseModel');
    const footer: Row[] = [{ text: model + ' · F5 ' + (waiting ? this.tr('approvalWaiting') : this.permissionLabel(this.composerPermission(tab))), tone: 'muted' }];
    if (!tab.resource) {
      const project = this.data.workspaces.find(item => item.id === this.home().workspace);
      if (project) footer.unshift({ text: this.tr('workspace') + ' · ' + project.name, tone: 'muted' });
      const template = this.data.templates.find(item => item.id === draft?.template);
      if (template) footer.unshift({ text: this.tr('template') + ' · ' + template.name, tone: 'muted' });
    }
    const recent = session?.turns.at(-1);
    if (recent?.estimate || recent?.usage) footer[0]!.text += ' · ' + this.tr('estimate', { count: recent.estimate ?? '—' })
      + ' · ' + this.tr('actualUsage', { count: recent.usage?.total ?? recent.usage?.input ?? '—' });
    if (session?.queue.length) footer.push({ text: this.tr('queued') + ' ' + session.queue.length, tone: 'muted' });
    if (draft?.references.length) footer.push({ text: draft.references.map(referenceLabel).join(' · '), tone: 'muted' });
    const slots = Math.max(1, height - footer.length - composer.length);
    const end = Math.max(slots, output.length - this.scroll);
    const timeline = output.slice(end - slots, end);
    return [...timeline, ...Array.from({ length: slots - timeline.length }, () => ({ text: '' })), ...footer, ...composer];
  }

  private paint(): void {
    if (this.stopped) return;
    const columns = Math.max(12, process.stdout.columns ?? 80);
    const rows = Math.max(5, process.stdout.rows ?? 24);
    const cells = Array.from({ length: rows }, () => Array.from({ length: columns }, () => ({ text: ' ', tone: '' })));
    const put = (x: number, y: number, value: string, max: number, tone = '') => {
      if (y < 0 || y >= rows || x < 0) return;
      const end = Math.min(columns, x + max);
      for (const ch of clean(value)) {
        const span = cellWidth(ch);
        if (x + span > end) break;
        cells[y]![x] = { text: ch, tone };
        if (span === 2) cells[y]![x + 1] = { text: '', tone };
        x += span;
      }
    };
    this.pointerMenu = undefined;
    const dashboard = rows - 1;
    for (const dock of visibleDocks(this.layout, columns < 55 || rows < 14)) {
      const x = Math.floor(dock.rect.x / extent * columns);
      const y = Math.floor(dock.rect.y / extent * dashboard);
      const width = Math.floor((dock.rect.x + dock.rect.width) / extent * columns) - x;
      const height = Math.floor((dock.rect.y + dock.rect.height) / extent * dashboard) - y;
      const tab = dock.tabs.find(item => tabKey(item) === dock.active)!;
      const tone = dock.id === this.layout.focus ? 'active' : 'muted';
      put(x, y, '─'.repeat(Math.max(0, width - 1)) + '┐', width, tone);
      put(x + 1, y, dock.tabs.map(item => (tabKey(item) === dock.active ? '▸ ' : '') + tabLabel(item, this.language())).join('  '), width - 3, tone);
      for (let line = 1; line < height; line++) put(x + width - 1, y + line, '│', 1, tone);
      this.pane(tab, width - 2, height - 1).slice(0, height - 1).forEach((row, index) => {
        const indentation = row.align === 'right'
          ? Math.max(0, width - 2 - textWidth(clean(row.text))) : 0;
        put(x + 1 + indentation, y + index + 1, row.text, width - 2 - indentation, row.tone);
      });
    }
    put(1, rows - 1, this.status || this.tr('connected'), columns - 2, this.status ? 'error' : 'muted');
    if (this.popup) {
      const popup = this.popup;
      const maximum = Math.max(1, Math.min(15, rows - 7));
      const lines: Row[] = [];
      let firstChoice = 0;
      let header = 0;
      if (popup.kind === 'command') {
        lines.push({ text: ':' + popup.input.slice(0, popup.caret) + '▏' + popup.input.slice(popup.caret), tone: 'active' });
        if (popup.error) lines.push({ text: popup.error, tone: 'error' });
        if (!popup.result) {
          const candidates = paletteCandidates(popup.input, this);
          const start = Math.max(0, popup.at - maximum + 1);
          lines.push(...candidates.slice(start, start + maximum).map((item, index) => ({
            text: ((index + start === popup.at) ? '▸ ' : '  ') + item.value + '  ' + item.label,
            tone: index + start === popup.at ? 'active' as const : undefined,
          })));
        }
      } else if (popup.kind === 'menu') {
        if (popup.caption) { lines.push({ text: popup.caption, tone: 'muted' }); header = 1 }
        const capacity = Math.max(1, maximum - header);
        const start = Math.max(0, popup.at - capacity + 1);
        firstChoice = start;
        lines.push(...popup.items.slice(start, start + capacity).map((item, index) => ({
          text: (index + start === popup.at ? '▸ ' : '  ') + item.label,
          tone: item.disabled ? 'muted' as const : index + start === popup.at ? 'active' as const : undefined,
        })));
      } else if (popup.kind === 'value') lines.push({ text: popup.label, tone: 'muted' },
        { text: popup.secret ? '•'.repeat(popup.input.length) + '▏' : popup.input + '▏', tone: 'active' });
      if (popup.kind === 'result' || popup.kind === 'command' && popup.result) {
        let items = popup.kind === 'result' ? popup.lines : popup.result!;
        const next = popup.kind === 'result' && popup.next;
        if (popup.kind === 'result' && popup.filePage) {
          const width = Math.min(columns - 3, Math.max(24, Math.floor(columns * 0.8))) - 3;
          items = items.flatMap(text => wrap(text, width));
        }
        const total = Math.max(1, Math.ceil(items.length / maximum));
        popup.page = Math.min(popup.page, total - 1);
        lines.push(...items.slice(popup.page * maximum, (popup.page + 1) * maximum).map(text => ({ text })));
        if (total > 1 || next) lines.push({ text: [
          total > 1 ? (popup.page + 1) + '/' + total : '',
          next ? this.tr('nextPage') + ' ↵' : '',
        ].filter(Boolean).join('  '), tone: 'muted' });
      }
      const size = { width: Math.min(columns - 3, Math.max(24, Math.floor(columns * 0.8))), height: Math.min(rows - 2, lines.length + 2) };
      const anchor = popup.kind === 'menu' ? popup.anchor : undefined;
      const placement = menuRect(anchor ?? { x: Math.floor((columns - size.width) / 2),
        y: Math.floor((rows - size.height) / 2), width: 0, height: 0 }, size,
        { x: 0, y: 0, width: columns, height: rows }, { point: Boolean(anchor) });
      this.pointerMenu = { area: placement, first: firstChoice, header, count: Math.max(0, Math.min(lines.length, placement.height - 2) - header) };
      for (let y = 0; y < placement.height; y += 1) {
        put(placement.x, placement.y + y, ' '.repeat(placement.width), placement.width);
        put(placement.x, placement.y + y, y === 0 || y === placement.height - 1 ? '─'.repeat(placement.width) : '│', placement.width, 'muted');
        if (y > 0 && y < placement.height - 1) put(placement.x + placement.width - 1, placement.y + y, '│', 1, 'muted');
      }
      lines.slice(0, placement.height - 2).forEach((line, i) => put(placement.x + 2, placement.y + i + 1, line.text, placement.width - 3, line.tone));
    }
    const theme = palettes[this.preference.theme];
    const depth = process.stdout.getColorDepth();
    const foreground = terminalColor(theme.text, depth);
    const color: Record<string, string> = { active: terminalColor(theme.accent, depth),
      muted: terminalColor(theme.muted, depth), error: terminalColor(theme.danger, depth) };
    const base = terminalColor(theme.background, depth, true);
    const output = cells.map(row => {
      let prior: string | undefined;
      return base + row.map(item => {
        if (item.tone === prior) return item.text;
        prior = item.tone;
        return (color[item.tone] ?? foreground) + item.text;
      }).join('');
    }).join('\r\n');
    if (output !== this.screen) { this.screen = output; process.stdout.write('\x1b[H' + output + '\x1b[0m') }
  }

  private async refresh(): Promise<void> {
    this.data = await this.call<Snapshot>('runtime.snapshot');
    const layout = syncSessionTabs(this.layout, this.data.sessions);
    if (layout !== this.layout) this.setLayout(layout);
  }
  private async update(): Promise<void> {
    if (this.readPending || this.stopped) return;
    this.readPending = true;
    try {
      await this.refresh();
      if (this.terminal) this.terminalText = (await this.call<{ data: string }>('terminal.read', { id: this.terminal })).data;
      this.paint();
    } catch (error) { this.status = errorText(error); this.paint() }
    finally { this.readPending = false }
  }
  async run(): Promise<void> {
    const keyboard = new PassThrough();
    emitKeypressEvents(keyboard);
    process.stdin.setRawMode(true);
    process.stdin.resume();
    process.stdout.write('\x1b[?1049h\x1b[?1000h\x1b[?1006h\x1b[?25l\x1b[2J');
    const events = new AbortController();
    const ended = Promise.withResolvers<void>();
    const stop = () => { this.stopped = true; this.lifetime.abort(); ended.resolve() };
    const keypress = (value: string, key: Key) => {
      if (key?.ctrl && key.name === 'c' && !this.terminal) { stop(); return }
      this.serial = this.serial.then(async () => {
        try { this.status = ''; await this.keypress(value ?? '', key ?? {}); if (!this.stopped) await this.refresh() }
        catch (error) { this.status = errorText(error) }
        this.paint();
      });
    };
    let pending: NodeJS.Timeout | undefined;
    const changed = (cursor: EventCursor) => {
      if (!newerThan(cursor, this.data.cursor)) return;
      pending ??= setTimeout(() => { pending = undefined; void this.update() }, 42);
    };
    const follow = async () => {
      while (!events.signal.aborted) {
        try {
          await this.update();
          await this.client.subscribe(changed, events.signal);
        } catch (error) {
          if (!events.signal.aborted) { this.status = errorText(error); this.paint() }
        }
        if (!events.signal.aborted) await delay(750, undefined, { signal: events.signal }).catch(() => undefined);
      }
    };
    const resize = () => this.paint();
    let tail = '';
    const decoder = new StringDecoder();
    const bytes = (chunk: Buffer) => {
      const value = tail + decoder.write(chunk);
      const incomplete = value.match(/\x1b\[<[0-9;]*$/u)?.[0] ?? '';
      const content = incomplete ? value.slice(0, -incomplete.length) : value;
      tail = incomplete;
      let offset = 0;
      for (const item of content.matchAll(/\x1b\[<(\d+);(\d+);(\d+)([mM])/gu)) {
        keyboard.write(content.slice(offset, item.index));
        offset = item.index + item[0].length;
        if (item[4] === 'M') this.serial = this.serial.then(async () => {
          try { await this.pointer(Number(item[1]), Number(item[2]) - 1, Number(item[3]) - 1); await this.refresh() }
          catch (error) { this.status = errorText(error) }
          this.paint();
        });
      }
      keyboard.write(content.slice(offset));
    };
    keyboard.on('keypress', keypress);
    process.stdin.on('data', bytes);
    process.stdin.once('end', stop);
    process.stdout.on('resize', resize);
    process.once('SIGTERM', stop);
    let following: Promise<void> | undefined;
    try {
      this.paint();
      following = follow();
      await ended.promise;
    } finally {
      events.abort();
      if (pending) clearTimeout(pending);
      await following;
      process.stdout.off('resize', resize);
      process.stdin.off('end', stop);
      process.off('SIGTERM', stop);
      process.stdin.off('data', bytes); process.stdin.setRawMode(false); process.stdin.pause();
      keyboard.off('keypress', keypress); keyboard.destroy();
      process.stdout.write('\x1b[0m\x1b[?1006l\x1b[?1000l\x1b[?25h\x1b[?1049l');
    }
  }
}

export async function runTui(): Promise<void> {
  const client = await clientFor('tui');
  try {
    const snap = await client.call<Snapshot>('runtime.snapshot');
    const root = storagePaths().tui;
    mkdirSync(root, { recursive: true, mode: 0o700 });
    const file = join(root, encodeURIComponent(snap.tree) + '.json');
    const drafts = await client.call<WorkbenchRecord[]>('workbench.list');
    await new Tui(client, snap, file, drafts).run();
  } finally { await client.close() }
}
