#!/usr/bin/env node
import { randomUUID } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import { defaultAppearance, readAppearance, readTypography } from '@mokrew/contracts/appearance';
import type { Appearance, TypographyPreferences } from '@mokrew/contracts/appearance';
import { newerThan } from '@mokrew/contracts/entries';
import type { EventCursor } from '@mokrew/contracts/entries';
import type { RuntimeConnection, SshPrompt } from '@mokrew/contracts/server';
import { canAssociateWorkspace, errorText } from '@mokrew/contracts/schema';
import type { Resource, Session, ToolResult, WorkbenchRecord, Workspace } from '@mokrew/contracts/schema';
import { referenceLabel } from '@mokrew/contracts/references';
import type { ConversationReference } from '@mokrew/contracts/references';
import type { TuiDirection, TuiFrame, TuiFrontend, TuiInput, TuiNavigation, TuiRect, TuiStyle, TuiSurface, TuiTextEditor } from '@mokrew/contracts/tui';
import { atomicWrite } from '@mokrew/storage';
import { connectLocal, dataDirectory, storagePaths } from '@mokrew/tree/transport';
import type { Client } from '@mokrew/tree/transport';
import { openInteractiveRuntime } from '@mokrew/tree/runtime-service';
import { withTuiFramework } from '@mokrew/tree/startup';
import { activeTurn, approvalDecision, approvalLabels, approvalOptions, composerActionLabels, composerButtons, composerContext, composerModels, composerPermission,
  composerPermissions, pendingApproval, prepareSubmission, resolveSessionHome } from '@mokrew/workbench/session-ui';
import type { DraftInput, SendMode } from '@mokrew/workbench/session-ui';
import { sessionDraftKey, sessionTreeRows, tabKey, validLayout } from '@mokrew/workbench/workbench';
import type { Layout, SessionTreeRow } from '@mokrew/workbench/workbench';
import { approvalCapability, describeTool } from '@mokrew/workbench/tool-ui';
import { say, thinkingChoices } from '@mokrew/workbench/workbench-ui';
import type { Label, Snapshot } from '@mokrew/workbench/workbench-ui';
import { palettes } from '@mokrew/workbench/theme/theme';
import { ConversationBody, clean } from './conversation.js';
import { SettingsPage } from './settings.js';
import type { Form } from './settings.js';
import { View } from './view.js';
import type { Choice, PageRegion, Pages, Tone } from './view.js';

type Page = 'tree' | 'conversation' | 'settings';
type DraftWrite = { slot: string; workspace?: string; session?: string; value: DraftInput };
type Position = Pages & { anchor?: { id: string; inset: number }; width?: number; length?: number };
type Preference = { page: Page; session?: string; workspace?: string; folds: string[];
  positions?: Record<string, Position>; lang?: string; theme?: 'light' | 'dark' };
type Layer = { id: string; title: string; rows(): Choice[]; status?: string; preferred?: string };
type Editing = { id: string; model: TuiTextEditor; change(value: string): void; multiline: boolean; composer?: boolean; command?: boolean };
type RuntimeSwitch = { action: 'use'; id: string } | { action: 'disconnect' };
type SshControls = { client: Client; state: RuntimeConnection; fonts?: TypographyPreferences };

const directions = new Set(['up', 'down', 'left', 'right']);
const newDraft = (): DraftInput => ({ text: '', references: [] });

class Tui {
  private preference: Preference = { page: 'tree', folds: [] };
  private readonly drafts = new Map<string, DraftInput>();
  private readonly cursors = new Map<string, number>();
  private readonly expandedInput = new Set<string>();
  private readonly draftRevisions = new Map<string, number>();
  private readonly dirtyDrafts = new Set<string>();
  private readonly pendingDrafts = new Map<string, { timer: ReturnType<typeof setTimeout>; write: DraftWrite }>();
  private readonly draftWrites = new Map<string, Promise<WorkbenchRecord>>();
  private readonly navigation = new Map<string, TuiNavigation>();
  private readonly pages = new Map<string, Pages>();
  private readonly layers: Layer[] = [];
  private readonly body: ConversationBody;
  private readonly settings: SettingsPage;
  private readonly lifetime = new AbortController();
  private switchRuntime?: (next: RuntimeSwitch) => void;
  private remoteOffline = false;
  private treeCache?: { sessions: Snapshot['sessions']; workspaces: Snapshot['workspaces']; folds: string[]; rows: SessionTreeRow[] };
  private view?: View;
  private editing?: Editing;
  private openingField?: string;
  private pageFocus?: string;
  private composerColumns = 1;
  private preferenceTimer?: ReturnType<typeof setTimeout>;
  private serial = Promise.resolve();
  private readPending = false;
  private snapshotRequest?: Promise<void>;
  private stopped = false;
  private exit?: () => void;
  private pending?: 'sending' | 'stopping';
  private status = '';
  private approvalShown?: string;
  private mcpInputShown?: string;
  private nextLayer = 0;

  constructor(readonly client: Client, private data: Snapshot, readonly path: string, drafts: WorkbenchRecord[],
    private readonly surface: TuiSurface, private readonly readAttachment: TuiFrontend['readAttachment'],
    private readonly exitAffectsOthers: () => Promise<boolean>, private readonly ssh?: SshControls) {
    this.body = new ConversationBody(surface);
    this.settings = new SettingsPage(this);
    this.acceptDrafts(drafts);
    try {
      if (!existsSync(path)) return;
      const old: Partial<Preference> & { layout?: Layout; home?: { workspace?: string } } = JSON.parse(readFileSync(path, 'utf8'));
      if (old.page === 'tree' || old.page === 'conversation' || old.page === 'settings') this.preference = { ...this.preference, ...old, page: old.page };
      else if (old.layout && validLayout(old.layout)) {
        const dock = old.layout.visible.find(item => item.id === old.layout!.focus);
        const tab = dock?.tabs.find(item => tabKey(item) === dock.active);
        if (tab?.type === 'session') {
          this.preference.page = 'conversation';
          this.preference.session = tab.resource;
        }
        this.preference.workspace = old.home?.workspace;
        if (Array.isArray(old.folds)) this.preference.folds = old.folds;
        this.preference.lang = old.lang;
        this.preference.theme = old.theme;
      }
    } catch { /* The default session tree is available without preferences. */ }
  }

  tr = (key: Label, values?: Record<string, string | number>): string => say(this.language(), key, values);
  snapshot = (): Snapshot => this.data;
  workspaceId = (): string | undefined => this.currentSession()?.workspaceId ?? this.home().workspace;
  showText = (title: string, lines: string[]): void => this.textDialog(title, lines);
  addMcpReference = (reference: ConversationReference): void => this.addReference(reference);
  appearance = (): Appearance => ({ ...readAppearance(this.data.settings, {
    ...defaultAppearance, language: this.preference.lang ?? defaultAppearance.language, theme: this.preference.theme ?? defaultAppearance.theme,
  }), ...this.ssh?.fonts });
  language(): string { return this.appearance().language }
  notify = (text: string): void => { this.status = text };
  call = <T>(action: string, args?: Record<string, unknown>, signal?: AbortSignal): Promise<T> =>
    this.client.call<T>(action, args, signal ?? this.lifetime.signal);
  updateAppearance = async (appearance: Partial<Appearance>): Promise<void> => {
    if (this.ssh?.state.target) {
      const { theme, language, ...fonts } = appearance;
      if (Object.keys(fonts).length) await this.ssh.client.call('settings.set', { values: { appearance: fonts } });
      if (theme !== undefined || language !== undefined) await this.call('settings.set', { values: { appearance: { theme, language } } });
    } else await this.call('settings.set', { values: { appearance } });
    await this.refresh();
  };

  private remember(): void {
    clearTimeout(this.preferenceTimer);
    this.preferenceTimer = setTimeout(() => this.save(), 180);
  }
  private save(): void {
    clearTimeout(this.preferenceTimer);
    this.preferenceTimer = undefined;
    try {
      const { page, session, workspace, folds, positions, lang, theme } = this.preference;
      atomicWrite(this.path, JSON.stringify({ page, session, workspace, folds, positions, lang, theme }));
    } catch (error) { this.status = errorText(error); this.surface.repaint() }
  }
  private pageState(id: string, follow = false): Pages {
    let pages = this.pages.get(id);
    if (!pages) { pages = { v: 0, h: 0, follow }; this.pages.set(id, pages) }
    return pages;
  }
  private nav(id: string): TuiNavigation {
    let manager = this.navigation.get(id);
    if (!manager) { manager = this.surface.navigation(); this.navigation.set(id, manager) }
    return manager;
  }
  private currentSession(): Session | undefined {
    return this.data.sessions.find(item => item.id === this.preference.session && !item.archive);
  }
  private home() {
    return resolveSessionHome(this.data.workspaces, this.data.defaultWorkspaceId, { workspace: this.preference.workspace });
  }
  private draftKey(): string { return this.currentSession()?.id ?? sessionDraftKey(this.home(), this.data.defaultWorkspaceId) }
  private draft(): DraftInput { return this.drafts.get(this.draftKey()) ?? newDraft() }
  private acceptDrafts(records: readonly WorkbenchRecord[]): void {
    const available = new Set(records.filter(record => record.kind === 'composer').map(record => record.slot));
    for (const key of this.draftRevisions.keys()) {
      if (!available.has(key) && !this.dirtyDrafts.has(key) && !this.draftWrites.has(key)
        && !(this.editing?.composer && key === this.draftKey())) {
        this.draftRevisions.delete(key);
        this.drafts.delete(key);
      }
    }
    for (const record of records) {
      if (record.kind !== 'composer' || this.pendingDrafts.has(record.slot) || this.draftWrites.has(record.slot) || this.dirtyDrafts.has(record.slot)) continue;
      if (this.editing?.composer && record.slot === this.draftKey()) continue;
      if (record.revision < (this.draftRevisions.get(record.slot) ?? 0)) continue;
      this.drafts.set(record.slot, record.value as unknown as DraftInput);
      this.draftRevisions.set(record.slot, record.revision);
    }
  }
  private setDraft(value: DraftInput): void {
    const slot = this.draftKey();
    this.drafts.set(slot, value);
    this.dirtyDrafts.add(slot);
    const write = this.draftWrite();
    clearTimeout(this.pendingDrafts.get(slot)?.timer);
    const timer = setTimeout(() => {
      this.pendingDrafts.delete(slot);
      void this.writeDraft(write).catch(error => { this.status = errorText(error); this.surface.repaint() });
    }, 300);
    this.pendingDrafts.set(slot, { timer, write });
  }
  private draftWrite(value = this.draft()): DraftWrite {
    const session = this.currentSession()?.id;
    return { slot: this.draftKey(), session, workspace: session ? undefined : this.home().workspace, value: structuredClone(value) };
  }
  private writeDraft(write: DraftWrite, signal?: AbortSignal): Promise<WorkbenchRecord> {
    const previous = this.draftWrites.get(write.slot);
    const persist = async () => {
      const saved = await this.call<WorkbenchRecord>('workbench.save', { kind: 'composer', ...write }, signal);
      this.draftRevisions.set(write.slot, saved.revision);
      if (JSON.stringify(this.drafts.get(write.slot)) === JSON.stringify(write.value)) this.dirtyDrafts.delete(write.slot);
      return saved;
    };
    const task = previous ? previous.then(persist, persist) : Promise.resolve().then(persist);
    this.draftWrites.set(write.slot, task);
    const settled = () => { if (this.draftWrites.get(write.slot) === task) this.draftWrites.delete(write.slot) };
    void task.then(settled, settled);
    return task;
  }
  private async send(mode?: SendMode): Promise<void> {
    const id = this.currentSession()?.id;
    const turn = activeTurn(this.currentSession());
    const draft = this.draft();
    const ui = composerButtons(draft, this.currentSession(), Boolean(composerModels(this.data, this.currentSession()).selection), this.pending);
    if (ui.waiting) { this.approval(); return }
    if (ui.busy || (!ui.canSend && !ui.retry)) return;
    const requested = mode ?? (draft.replace ? 'replace' : 'send');
    const submission = !mode && draft.submission ? draft.submission
      : prepareSubmission(draft, requested, randomUUID, id ? undefined : this.home(), id ? undefined : this.language(),
        requested === 'steer' ? turn?.id : undefined);
    const value = { ...draft, submission };
    const write = this.draftWrite(value);
    this.drafts.set(write.slot, value);
    clearTimeout(this.pendingDrafts.get(write.slot)?.timer);
    this.pendingDrafts.delete(write.slot);
    this.pending = 'sending';
    this.surface.repaint('input');
    try {
      const saved = await this.writeDraft(write);
      const result = await this.call<{ sessionId: string }>('message.send', {
        composer: { key: saved.key, revision: saved.revision }, ...submission, session: id,
        text: value.text, references: value.references, expectedTurnId: value.replace?.turnId, expectedInputId: value.replace?.requestId,
      });
      this.drafts.delete(write.slot);
      this.draftRevisions.delete(write.slot);
      this.dirtyDrafts.delete(write.slot);
      this.cursors.delete(write.slot);
      this.editing = undefined;
      const positions = this.preference.positions ??= {};
      positions[result.sessionId] = { v: 0, h: 0, follow: true };
      if (!id) await this.openSession(result.sessionId);
    } finally { this.pending = undefined }
  }
  private async stop(): Promise<void> {
    const session = this.currentSession();
    if (!session?.activeTurnId) return;
    this.pending = 'stopping';
    this.surface.repaint('input');
    try { await this.call('session.stop', { id: session.id, turnId: session.activeTurnId }) }
    finally { this.pending = undefined }
  }

  private closeLayer(): void {
    const layer = this.layers.pop();
    if (!layer) return;
    this.navigation.delete(layer.id);
    this.pages.delete(layer.id);
    if (this.editing?.id.startsWith(layer.id + ':')) this.editing = undefined;
  }
  private closeLayers(): void { while (this.layers.length) this.closeLayer() }
  private layer(title: string, rows: Layer['rows']): Layer {
    const layer = { id: 'layer:' + ++this.nextLayer, title, rows };
    this.layers.push(layer);
    return layer;
  }
  menu = (title: string, choices: Choice[], preferred?: string): void => {
    const layer = this.layer(title, () => choices.length ? choices : [{ id: 'empty', label: this.tr('none'), disabled: true, use() {} }]);
    layer.preferred = preferred;
  };
  private textDialog(title: string, lines: string[]): void {
    this.layer(title, () => lines.map((label, i) => ({ id: 'text:' + i, label, disabled: true, use() {} })));
  }
  form = (form: Form): void => {
    const values = Object.fromEntries(form.fields.map(field => [field.id, field.value ?? field.options?.[0]?.value ?? '']));
    const layer = this.layer(form.title, () => [
      ...form.fields.map(field => {
        const id = layer.id + ':' + field.id;
        const value = values[field.id] ?? '';
        const shown = this.editing?.id === id && !field.secret
          ? value.slice(0, this.editing.model.cursor) + '▏' + value.slice(this.editing.model.cursor)
          : field.secret ? '•'.repeat(Math.min(12, value.length)) : field.options?.find(option => option.value === value)?.label ?? value;
        return { id, label: field.label + ' · ' + shown.replaceAll('\n', ' ↵ '), close: false, use: () => {
          if (field.options) this.menu(field.label, field.options.map(option => ({ id: option.value, label: option.label,
            use: () => { values[field.id] = option.value } })));
          else this.editing = { id, model: this.surface.editor(value), multiline: Boolean(field.multiline),
            change: next => { values[field.id] = next } };
        } };
      }),
      ...(form.reset ? [{ id: 'reset', label: this.tr('restoreDefaults'), close: false, use: () => Object.assign(values, form.reset) }] : []),
      ...(form.test ? [{ id: 'test', label: this.tr('testConnection'), close: false, use: async () => {
        layer.status = this.tr('running');
        this.surface.repaint('input');
        try { layer.status = await form.test!({ ...values }) } catch (error) { layer.status = errorText(error) }
      } }] : []),
      { id: 'save', label: this.tr(form.submit ?? 'save'), use: () => form.save({ ...values }) },
    ]);
  };
  private ask(title: string, apply: (text: string) => unknown | Promise<unknown>, value = ''): void {
    this.form({ title, fields: [{ id: 'value', label: title, value }], save: next => apply(next.value ?? '') });
  }
  private pageMenu(): void {
    this.editing = undefined;
    if (this.activeLayer()?.title === this.tr('pageMenu')) { this.closeLayer(); return }
    this.closeLayers();
    this.menu(this.tr('pageMenu'), ([
      ['tree', 'sessionTree'], ['conversation', 'session'], ['settings', 'settings'],
    ] as const).map(([page, label]) => ({
      id: 'page:' + page, label: (page === this.preference.page ? '✓ ' : '') + this.tr(label),
      use: () => this.openPage(page),
    })), 'page:' + this.preference.page);
  }
  private openPage(page: Page): void {
    this.closeLayers();
    this.editing = undefined;
    this.preference.page = page;
    this.remember();
  }
  private async openSession(id: string): Promise<void> {
    await this.refresh();
    if (!this.data.sessions.some(item => item.id === id && !item.archive)) {
      await this.refresh();
      if (!this.data.sessions.some(item => item.id === id && !item.archive)) throw new Error(this.tr('sessionUnavailable'));
    }
    this.preference.session = id;
    this.openPage('conversation');
  }
  private newSession(workspace?: string): void {
    const selected = workspace ?? this.currentSession()?.workspaceId ?? this.home().workspace;
    delete this.preference.session;
    this.preference.workspace = resolveSessionHome(this.data.workspaces, this.data.defaultWorkspaceId, { workspace: selected }).workspace;
    this.openPage('conversation');
    this.openingField = 'workspace';
  }
  private chooseWorkspace(apply: (workspace: Workspace) => unknown | Promise<unknown>, excluded?: string): void {
    this.menu(this.tr('chooseWorkspace'), this.data.workspaces.filter(item => item.id !== excluded).map(workspace => ({
      id: workspace.id, label: (this.home().workspace === workspace.id ? '✓ ' : '') + workspace.name
        + (workspace.path ? ' · ' + workspace.path : ''), use: () => apply(workspace),
    })), this.home().workspace);
  }
  private workspacePicker(): void {
    this.chooseWorkspace(workspace => { this.preference.workspace = workspace.id; this.remember() });
  }
  private chooseTemplate(): void {
    const apply = (template?: string) => this.setDraft({ ...this.draft(), template, submission: undefined });
    this.menu(this.tr('template'), [
      { id: 'default', label: this.tr('defaultSystemPrompt'), use: () => apply() },
      ...this.data.templates.map(template => ({ id: template.id, label: template.category + ' · ' + template.name, use: () => apply(template.id) })),
    ]);
  }
  private tree(): SessionTreeRow[] {
    const { sessions, workspaces, defaultWorkspaceId } = this.data;
    const folds = this.preference.folds;
    const cached = this.treeCache;
    if (cached?.sessions === sessions && cached.workspaces === workspaces && cached.folds === folds) return cached.rows;
    const rows = sessionTreeRows(workspaces, sessions, new Set(folds), defaultWorkspaceId);
    this.treeCache = { sessions, workspaces, folds, rows };
    return rows;
  }
  private fold(row: SessionTreeRow): void {
    const folds = this.preference.folds;
    this.preference.folds = folds.includes(row.key) ? folds.filter(key => key !== row.key) : [...folds, row.key];
    this.remember();
  }
  private treeActions(row: SessionTreeRow): void {
    if (row.kind === 'workspace') {
      const workspace = row.workspace;
      this.menu(workspace?.name ?? this.tr('unassignedWorkspace'), [
        { id: 'new', label: this.tr('newSession'), use: () => this.newSession(workspace?.id) },
        ...(workspace ? [{ id: 'select', label: this.tr('useToolWorkspace'), use: () => this.call('workspace.select', { id: workspace.id }) }] : []),
      ]);
      return;
    }
    const session = row.session;
    this.menu(session.name, [
      { id: 'open', label: this.tr('open'), use: () => this.openSession(session.id) },
      { id: 'rename', label: this.tr('rename'), use: () => this.ask(this.tr('name'), name =>
        this.call('session.rename', { id: session.id, name }), session.name) },
      ...(canAssociateWorkspace(session) ? [{ id: 'associate', label: this.tr('associateWorkspace'), use: () => this.chooseWorkspace(
        workspace => this.call('session.associate', { id: session.id, workspace: workspace.id }), session.workspaceId) }] : []),
      { id: 'stop', label: this.tr('stop'), disabled: !session.activeTurnId, use: () => this.call('session.stop', { id: session.id }) },
      { id: 'archive', label: this.tr('archive'), use: () => this.call('session.archive.add', { id: session.id }) },
    ]);
  }

  private modelMenu(): void {
    const session = this.currentSession();
    const { choices, provider } = composerModels(this.data, session);
    if (!provider || !choices.length) { this.configureProvider(); return }
    this.menu(this.tr('chooseModel'), choices.map(model => ({
      id: model.id, label: model.label, use: () => this.call('model.use', { provider: provider.id, modelId: model.id,
        session: session?.id, currentProvider: true }),
    })));
  }
  private thinkingMenu(): void {
    const session = this.currentSession();
    const { choices, selection } = composerModels(this.data, session);
    const model = choices.find(choice => choice.id === selection?.modelId);
    if (!selection || !model) return;
    this.menu(this.tr('thinkingOptions'), thinkingChoices(model.thinking).map((option, index) => ({
      id: 'thinking:' + index, label: option.label, use: () => this.call('model.use', { provider: selection.providerId, modelId: selection.modelId,
        session: session?.id, currentProvider: true, thinking: option.thinking }),
    })));
  }
  private permissionMenu(): void {
    const session = this.currentSession();
    const current = composerPermission(this.draft(), session);
    this.menu(this.tr('permissionMode'), composerPermissions.map(([mode, label]) => ({
      id: mode, label: (current === mode ? '✓ ' : '') + this.tr(label), use: () => {
        if (session) return this.call('session.permissionMode', { id: session.id, mode });
        this.setDraft({ ...this.draft(), permissionMode: mode, submission: undefined });
      },
    })));
  }
  private configureProvider(): void { this.settings.section = 'providers'; this.openPage('settings') }

  private approval(): void {
    const pending = pendingApproval(this.currentSession());
    if (!pending) return;
    const { targets, scopes, workspace } = approvalOptions(pending, this.data.workspaces);
    let target = targets[0]!;
    let scope = scopes[0]!;
    const labels = { file: 'approvalTargetFile', directory: 'approvalTargetDirectory', operation: 'approvalTargetOperation' } as const;
    const scopeLabels = { session: 'approvalScopeSession', workspace: 'approvalScopeWorkspace' } as const;
    const resolve = async (decision: 'allow' | 'deny') => {
      const active = pendingApproval(this.currentSession());
      if (!active || active.request.id !== pending.request.id) return;
      await this.call('approval.resolve', approvalDecision(pending, decision, target, scope));
    };
    const capability = approvalCapability(pending.request.targets[0]);
    const details = targets.includes('operation') && Object.keys(pending.call.input).length > 0;
    const description = describeTool(this.data, pending.session, pending.call, this.tr);
    const actions = approvalLabels(pending);
    const title = this.tr(actions.title) + ' · ' + description.title;
    const layer = this.layer(title, () => [
      ...(capability ? [{ id: 'coverage', label: this.tr(capability[1]), disabled: true, use() {} }] : []),
      ...(target === 'directory' ? pending.request.directoryTargets ?? pending.request.targets : pending.request.targets)
        .map((entry, i) => ({ id: 'target:' + i, label: entry.label ?? entry.value, disabled: true, use() {} })),
      ...(!pending.request.once ? [
        { id: 'targetKind', label: this.tr(labels[target]), close: false, use: () => this.menu(this.tr('approvalTarget'),
          targets.map(kind => ({ id: kind, label: this.tr(labels[kind]), use: () => { target = kind } }))) },
        { id: 'scope', label: this.tr(scopeLabels[scope]) + (scope === 'workspace' && workspace ? ' · ' + workspace.name : ''),
          close: false, use: () => this.menu(this.tr('approvalScope'), scopes.map(value => ({
            id: value, label: this.tr(scopeLabels[value]), use: () => { scope = value },
          }))) },
      ] : []),
      ...(details ? [{ id: 'details', label: this.tr('approvalCommandDetails'), close: false, use: () =>
        this.textDialog(this.tr('approvalCommandDetails'), JSON.stringify(pending.call.input, null, 2).split('\n')) }] : []),
      { id: 'deny', label: this.tr('approvalReject'), use: () => resolve('deny') },
      { id: 'allow', label: this.tr(actions.allow), use: () => resolve('allow') },
    ]);
    layer.id = 'approval:' + pending.request.id;
    this.approvalShown = pending.request.id;
  }

  private addReference(reference: ConversationReference): void {
    this.setDraft({ ...this.draft(), references: [...this.draft().references, reference], submission: undefined });
  }
  private references(): void {
    const session = this.currentSession();
    const workspace = session?.workspaceId ?? this.home().workspace;
    this.menu(this.tr('attach'), [
      { id: 'file', label: this.tr('files'), use: () => this.ask(this.tr('path'), async path => {
        const found = await this.call<ToolResult>('tool.invoke', { name: 'file_inspect', session: session?.id, workspace, input: { path } });
        if (!found.ok) throw new Error(found.text);
        const value = found.value as { path: string; name: string; kind: string };
        this.addReference({ kind: value.kind === 'directory' ? 'directory' : 'file', path: value.path, name: value.name });
      }) },
      { id: 'upload', label: this.tr('pickerDeviceUpload'), use: () => this.ask(this.tr('path'), async path => {
        const resource = await this.call<Resource>('resource.upload', { ...this.readAttachment(path), workspace });
        this.addReference({ kind: 'resource', id: resource.id, name: resource.name });
      }) },
      { id: 'skill', label: this.tr('chooseSkillReference'), use: async () => {
        const skills = await this.call<{ id: string; name: string }[]>('skill.list');
        this.menu(this.tr('chooseSkillReference'), skills.map(skill => ({ id: skill.id, label: skill.name, use: async () => {
          const value = await this.call<{ id: string; name: string; body: string }>('skill.show', { id: skill.id });
          this.addReference({ kind: 'skill', id: value.id, name: value.name, content: value.body });
        } })));
      } },
      ...this.draft().references.map((ref, index) => ({ id: 'reference:' + index, label: this.tr('close') + ' · ' + referenceLabel(ref),
        use: () => this.setDraft({ ...this.draft(), references: this.draft().references.filter((_item, i) => i !== index), submission: undefined }) })),
    ]);
  }
  private inputDetails(): void {
    const session = this.currentSession();
    const work = this.data.workspaces.find(item => item.id === (session?.workspaceId ?? this.home().workspace));
    const { selection } = composerModels(this.data, session);
    const draft = this.draft();
    const { turn } = composerContext(session, selection);
    const items = [
      this.tr('workspace') + ' · ' + (work?.name ?? this.tr('none')),
      this.tr('model') + ' · ' + (selection?.modelId ?? this.tr('chooseModel')),
      this.tr('permissionMode') + ' · ' + this.tr(composerPermissions.find(([value]) => value === composerPermission(draft, session))![1]),
      ...draft.references.map(ref => '↳ ' + referenceLabel(ref)),
      ...(turn?.estimate !== undefined ? [this.tr('inputEstimate') + ' · ' + turn.estimate] : []),
      ...(turn?.inputBudget !== undefined ? [this.tr('inputBudget') + ' · ' + turn.inputBudget] : []),
      ...(turn?.usage?.total !== undefined ? [this.tr('actualUsage', { count: turn.usage.total })] : []),
    ];
    this.textDialog(this.tr('inputDetails'), items);
  }
  private alternatives(): void {
    this.menu(this.tr('session'), [
      { id: 'queue', label: this.tr('queueMessage'), use: () => this.send('send') },
      { id: 'steer', label: this.tr('steer'), use: () => this.send('steer') },
      { id: 'stop', label: this.tr('stop'), use: () => this.stop() },
    ]);
  }

  private horizontal(region: PageRegion): void {
    this.menu('H ' + (region.pages.h + 1) + '/' + region.horizontal, [
      { id: 'previous', label: '−', disabled: region.pages.h <= 0, use: () => this.turnPage(region, -1, true) },
      { id: 'next', label: '+', disabled: region.pages.h >= region.horizontal - 1, use: () => this.turnPage(region, 1, true) },
      { id: 'jump', label: this.tr('choosePage'), use: () => this.ask('H 1–' + region.horizontal, value => {
        const page = Number(value);
        if (!Number.isInteger(page) || page < 1 || page > region.horizontal) throw new Error(this.tr('choosePage'));
        region.pages.h = page - 1;
        this.remember();
      }, String(region.pages.h + 1)) },
    ]);
  }
  private turnPage(region: PageRegion, delta: number, horizontal = false): void {
    const key = horizontal ? 'h' : 'v';
    const count = horizontal ? region.horizontal : region.vertical;
    const next = Math.max(0, Math.min(count - 1, region.pages[key] + delta));
    if (!horizontal && next !== region.pages[key] && !this.editing) this.pageFocus = region.id;
    region.pages[key] = next;
    if (!horizontal && region.id.startsWith('timeline:')) region.pages.follow = region.pages.v === count - 1;
    this.remember();
  }
  private activeLayer(): Layer | undefined { return this.layers.at(-1) }
  private scope(): string { return this.activeLayer()?.id ?? this.preference.page }

  private async activate(choice?: Choice): Promise<void> {
    if (!choice || choice.disabled) return;
    const layer = this.activeLayer();
    await choice.use();
    if (layer && layer === this.activeLayer() && choice.close !== false) this.closeLayer();
  }
  private startEditing(): void {
    if (pendingApproval(this.currentSession())) { this.approval(); return }
    const key = this.draftKey();
    const draft = this.draft();
    this.editing = { id: 'composer', model: this.surface.editor(draft.text, this.cursors.get(key)), multiline: true, composer: true,
      change: text => this.setDraft({ ...this.draft(), text, submission: undefined }) };
    this.nav('conversation').focus('composer');
  }

  private commandChoices(value: string): { value: string; label: string }[] {
    const text = value.trimStart();
    if (text.startsWith('connect ') && this.ssh) {
      const prefix = text.slice(8).trim();
      return this.ssh.state.hosts.filter(host => host.startsWith(prefix)).map(host => ({ value: 'connect ' + host, label: host }));
    }
    const commands = [{ value: 'quit', label: 'quit · ' + this.tr('quitTui') }];
    if (this.ssh) commands.unshift({ value: 'connect ', label: 'connect · ' + this.tr('sshConnect') });
    if (this.ssh?.state.target) commands.splice(1, 0, { value: 'disconnect', label: 'disconnect · ' + this.tr('sshDisconnect') });
    return commands.filter(command => command.value.startsWith(text));
  }

  private commandPanel(): void {
    const layer = this.layer(this.tr('tuiCommands'), () => {
      const editor = this.editing!.model;
      return [
        { id: layer.id + ':input', label: ':' + editor.value.slice(0, editor.cursor) + '▏' + editor.value.slice(editor.cursor),
          disabled: true, use() {} },
        ...this.commandChoices(editor.value).map((choice, index) => ({
          id: layer.id + ':command:' + index, label: choice.label, close: false,
          use: () => { if (this.editing?.command) this.editing.model = this.surface.editor(choice.value) },
        })),
      ];
    });
    layer.preferred = layer.id + ':command:0';
    layer.status = this.tr('tuiCommandKeys');
    this.editing = { id: layer.id + ':input', model: this.surface.editor(''), multiline: false, command: true, change() {} };
    if (this.ssh) void this.ssh.client.call<RuntimeConnection>('runtime.ssh.status').then(state => {
      this.ssh!.state = state;
      if (!this.stopped) this.surface.repaint();
    }).catch(() => {});
  }

  private command(value: string, choice?: { value: string }): void {
    const command = value.trim();
    if (command === 'quit') { this.closeLayer(); this.exit?.(); return }
    if (command === 'disconnect' && this.ssh?.state.target) {
      this.closeLayer();
      this.switchRuntime?.({ action: 'disconnect' });
      return;
    }
    if (command === 'connect' && this.ssh) {
      if (value.endsWith(' ') && choice?.value.startsWith('connect ') && choice.value.length > 8) {
        this.closeLayer();
        this.connectHost(choice.value.slice(8));
      } else if (this.editing) this.editing.model = this.surface.editor('connect ');
      return;
    }
    if (command.startsWith('connect ') && this.ssh) {
      this.closeLayer();
      this.connectHost(command.slice(8).trim());
      return;
    }
    const layer = this.activeLayer();
    if (layer) layer.status = this.tr('tuiUnknownCommand');
  }

  private sshPrompt(client: Client, attempt: string, prompt: SshPrompt): void {
    const reply = (response: string | null) => client.call('runtime.ssh.answer', { id: attempt, prompt: prompt.id, response });
    if (prompt.kind === 'secret') {
      this.form({ title: this.tr('sshVerify'), fields: [{ id: 'answer', label: prompt.text, secret: true }],
        submit: 'connect', save: values => reply(values.answer ?? '') });
    } else {
      this.menu(this.tr('sshVerify'), [
        ...prompt.text.split('\n').map((label, index) => ({ id: 'prompt:' + index, label, disabled: true, use() {} })),
        { id: 'cancel', label: this.tr('cancel'), use: () => reply(null) },
        { id: 'answer', label: this.tr(prompt.kind === 'confirm' ? 'sshTrust' : 'connect'),
          use: () => reply(prompt.kind === 'confirm' ? 'yes' : '') },
      ], 'cancel');
    }
  }

  private connectHost(host: string): void {
    const client = this.ssh!.client;
    const layer = this.layer(this.tr('sshConnect'), () => [
      { id: 'connecting', label: this.tr('sshConnecting', { host }), disabled: true, use() {} },
      { id: 'cancel', label: this.tr('cancel'), use() {} },
    ]);
    layer.preferred = 'cancel';
    const stillOpen = () => !this.stopped && this.layers.includes(layer);
    void (async () => {
      let id: string | undefined;
      let ready = false;
      let prompt: string | undefined;
      try {
        let state = await client.call<RuntimeConnection>('runtime.ssh.connect', { host });
        id = state.attempt?.id;
        while (stillOpen() && id) {
          const attempt = state.attempt;
          if (!attempt || attempt.id !== id) throw new Error(this.tr('disconnected'));
          if (attempt.state === 'failed') throw new Error(attempt.error ?? this.tr('disconnected'));
          if (attempt.state === 'ready') {
            ready = true;
            this.switchRuntime?.({ action: 'use', id });
            return;
          }
          if (attempt.prompt && (attempt.prompt.id !== prompt || this.activeLayer() === layer)) {
            prompt = attempt.prompt.id;
            this.sshPrompt(client, id, attempt.prompt);
            this.surface.repaint();
          }
          await delay(150, undefined, { signal: this.lifetime.signal });
          state = await client.call<RuntimeConnection>('runtime.ssh.status', {}, this.lifetime.signal);
        }
      } catch (error) {
        if (stillOpen()) { this.closeLayers(); this.status = errorText(error); this.surface.repaint() }
      } finally {
        if (id && !ready) await client.call('runtime.ssh.cancel', { id }, AbortSignal.timeout(1000)).catch(() => {});
      }
    })();
  }

  private async input(event: TuiInput): Promise<void> {
    const view = this.view;
    if (!view) return;
    const layer = this.activeLayer();
    if (event.kind === 'key' && (event.name === 'f2' || !this.editing && (event.text === '`' || event.text === '~'))) {
      this.pageMenu();
      return;
    }
    if (event.kind === 'mouse') {
      if (event.button & 32) return;
      const region = view.regionAt(event.x, event.y);
      if (event.button & 64) {
        if (region) this.turnPage(region, event.button & 1 ? 1 : -1, Boolean(event.button & 4));
        return;
      }
      const hit = view.hit(event.x, event.y);
      if (!hit) return;
      if (!this.editing?.command) this.editing = undefined;
      view.focus(hit.id);
      if ((event.button & 3) === 2 && !layer) {
        const row = this.tree().find(item => 'tree:' + item.key === hit.id);
        if (this.preference.page === 'tree' && row) { this.treeActions(row); return }
      }
      await this.activate(hit);
      return;
    }

    if (event.kind === 'key' && event.name === 'escape') {
      if (this.editing?.command) this.closeLayer();
      else if (this.editing) this.editing = undefined;
      else if (layer) this.closeLayer();
      else if (this.preference.page !== 'tree') this.openPage('tree');
      return;
    }
    if (this.editing) {
      const editing = this.editing;
      if (editing.command && event.kind === 'key') {
        const choices = this.commandChoices(editing.model.value);
        const index = Math.max(0, choices.findIndex((_, item) => view.focusId === layer?.id + ':command:' + item));
        if (event.name === 'tab') {
          const choice = choices[index];
          if (choice) editing.model = this.surface.editor(choice.value);
          return;
        }
        if (event.name === 'enter') {
          this.command(editing.model.value, choices[index]);
          return;
        }
        if (event.name === 'up' || event.name === 'down') {
          if (layer && choices.length) {
            const offset = event.name === 'up' ? choices.length - 1 : 1;
            view.focus(layer.id + ':command:' + (index + offset) % choices.length);
          }
          return;
        }
      }
      if (event.kind === 'key' && event.name === 'enter' && !event.alt && !event.shift && !event.meta && event.sequence !== '\n') {
        if (editing.composer) await this.send();
        else this.editing = undefined;
        return;
      }
      const before = editing.model.value;
      if (editing.model.edit(event, editing.multiline, editing.composer ? this.composerColumns : undefined)) {
        if (editing.composer) this.cursors.set(this.draftKey(), editing.model.cursor);
        if (editing.model.value !== before) {
          if (editing.command && layer) layer.status = this.tr('tuiCommandKeys');
          editing.change(clean(editing.model.value));
        }
      }
      return;
    }
    if (event.kind !== 'key') return;
    if (event.text === ':' && !event.ctrl && !event.alt && !event.meta) { this.commandPanel(); return }
    const nav = this.nav(this.scope());
    if (event.name === 'f10' && !layer) {
      const row = this.tree().find(item => 'tree:' + item.key === nav.activeId);
      if (row && this.preference.page === 'tree') this.treeActions(row);
      else if (this.preference.page === 'conversation') this.alternatives();
      return;
    }
    if (!layer && event.name === 'f4' && this.preference.page === 'conversation') { this.modelMenu(); return }
    if (!layer && event.name === 'f5' && this.preference.page === 'conversation') {
      if (pendingApproval(this.currentSession())) this.approval();
      else this.permissionMenu();
      return;
    }
    if (!layer && event.text === 'n') { this.newSession(); return }
    if (!layer && event.text === 'i' && this.preference.page === 'conversation') { this.startEditing(); return }
    const forward = event.text === '+' || event.name === 'add' || event.shift && event.name === '=';
    const backward = event.text === '-' || event.text === '_' || event.name === 'subtract';
    if (forward || backward) {
      const region = view.regionForFocus() ?? view.defaultRegion;
      if (region) this.turnPage(region, forward ? 1 : -1, Boolean(event.shift || event.text === '_'));
      return;
    }
    if (directions.has(event.name)) { nav.direction(event.name as TuiDirection); return }
    if (event.name === 'tab') {
      if (event.shift) nav.focusPrevious(); else nav.focusNext();
      return;
    }
    if (event.name === 'enter') await this.activate(view.focused);
  }

  private treeView(view: View, area: TuiRect): void {
    const bodyY = view.buttons({ ...area, y: area.y + 1 }, [
      { id: 'tree:new', label: this.tr('newSession'), use: () => this.newSession() },
      { id: 'tree:workspace', label: this.tr('chooseWorkspace'), use: () => this.chooseWorkspace(async workspace => {
        await this.call('workspace.select', { id: workspace.id });
        this.preference.workspace = workspace.id;
        const index = this.tree().findIndex(item => item.kind === 'workspace' && item.workspace?.id === workspace.id);
        if (index >= 0) {
          const region = this.view?.defaultRegion;
          if (region) region.pages.v = Math.floor(index / Math.max(1, region.area.height));
          this.openingField = 'tree:workspace:' + workspace.id;
        }
      }) },
      { id: 'tree:add', label: this.tr('addWorkspace'), use: () => this.ask(this.tr('path'), async path => {
        const workspace = await this.call<Workspace>('workspace.add', { path });
        this.newSession(workspace.id);
      }) },
      { id: 'tree:archive', label: this.tr('archive'), use: () => this.menu(this.tr('archive'), this.data.sessions.filter(item => item.archive)
        .map(item => ({ id: item.id, label: item.name + ' · ' + this.tr('restore'), use: () => this.call('session.archive.restore', { id: item.id }) }))) },
    ]);
    const rows = this.tree().map((row): Choice => {
      if (row.kind === 'workspace') return {
        id: 'tree:' + row.key, label: (this.preference.folds.includes(row.key) ? '▸ ' : '▾ ') + (row.workspace?.name ?? this.tr('unassignedWorkspace')),
        use: () => this.fold(row),
      };
      const turn = activeTurn(row.session);
      const selected = this.preference.session === row.session.id ? '• ' : '  ';
      const status = turn ? ' · ' + this.tr(turn.status === 'waiting' ? 'approvalWaiting' : turn.status === 'stopping' ? 'stopping' : 'running') : '';
      return { id: 'tree:' + row.key, label: '  '.repeat(row.depth) + selected + row.session.name + status, use: () => this.openSession(row.session.id) };
    });
    const y = bodyY + 1;
    view.list('tree', { ...area, y, height: Math.max(1, area.y + area.height - y) }, rows, this.pageState('tree'),
      this.tr('sessionTree'), region => this.horizontal(region), 0);
  }

  private composerChoices(session: Session | undefined): Choice[] {
    const draft = this.draft();
    const { selection, choices } = composerModels(this.data, session);
    const model = choices.find(item => item.id === selection?.modelId);
    const thinking = model && thinkingChoices(model.thinking);
    const current = thinking?.find(item => item.thinking && (item.thinking.level
      ? item.thinking.level === selection?.thinking?.level : item.thinking.mode === selection?.thinking?.mode)) ?? thinking?.[0];
    const result = composerButtons(draft, session, Boolean(selection), this.pending);
    const { ratio } = composerContext(session, selection);
    const context = ratio === undefined ? '' : ' · ' + (ratio && ratio < .01 ? '<1%' : Math.round(ratio * 100) + '%');
    const key = this.draftKey();
    const expanded = this.expandedInput.has(key);
    const permission = composerPermissions.find(([mode]) => mode === composerPermission(draft, session))!;
    return [
      { id: 'attach', label: this.tr('attach') + (draft.references.length ? ' (' + draft.references.length + ')' : ''), use: () => this.references(), disabled: result.waiting },
      { id: 'model', label: model?.label ?? this.tr('chooseModel'), use: () => this.modelMenu() },
      ...(current ? [{ id: 'thinking', label: this.tr('thinkingOptions') + ' · ' + current.label,
        use: () => this.thinkingMenu(), disabled: (thinking?.length ?? 0) < 2 }] : []),
      { id: 'permission', label: this.tr(permission[1]), use: () => this.permissionMenu() },
      { id: 'details', label: this.tr('inputDetails') + context, use: () => this.inputDetails() },
      { id: 'longform', label: this.tr(expanded ? 'collapse' : 'longForm'), disabled: result.waiting,
        use: () => { if (expanded) this.expandedInput.delete(key); else this.expandedInput.add(key); this.openingField = 'composer' } },
      { id: 'primary', label: this.tr(composerActionLabels[result.action]), disabled: result.disabled,
        use: () => result.action === 'stop' ? this.stop() : this.send() },
      ...(result.alternatives ? [{ id: 'alternatives', label: this.tr('moreActions'), use: () => this.alternatives() }] : []),
      ...(result.waiting ? [{ id: 'approval', label: this.tr('approvalRequired'), use: () => this.approval() }] : []),
    ];
  }
  private rowCount(view: View, width: number, choices: readonly Choice[]): number {
    let rows = 1;
    let columns = 0;
    for (const choice of choices) {
      const size = Math.min(width, view.surface.textWidth('[' + choice.label + ']'));
      if (columns && columns + size > width) { columns = 0; rows++ }
      columns += size + 1;
    }
    return rows;
  }

  private conversation(view: View, area: TuiRect): void {
    const session = this.currentSession();
    this.composerColumns = Math.max(1, area.width - 2);
    const buttons = this.composerChoices(session);
    const toolHeight = this.rowCount(view, area.width, buttons);
    const expanded = this.expandedInput.has(this.draftKey()) && !pendingApproval(session);
    const editorHeight = expanded ? Math.max(1, Math.floor(area.height * .57)) : Math.min(4, Math.max(1, Math.floor(area.height / 4)));
    const editorY = Math.max(area.y + 1, area.y + area.height - toolHeight - editorHeight);
    const textEnd = editorY - 1;
    const body = { ...area, y: area.y + 1, height: Math.max(1, textEnd - area.y - 1) };
    if (session) this.timeline(view, body, session);
    else {
      const work = this.data.workspaces.find(item => item.id === this.home().workspace);
      const template = this.data.templates.find(item => item.id === this.draft().template);
      const y = body.y + Math.max(0, Math.floor(body.height / 2) - 2);
      view.text(area.x, y, this.tr('sessionHome'), area.width, 'accent');
      view.buttons({ ...area, y: y + 1 }, [
        { id: 'workspace', label: this.tr('workspace') + ' · ' + (work?.name ?? this.tr('chooseWorkspace')),
          use: () => this.workspacePicker(), disabled: Boolean(this.draft().submission) },
        { id: 'template', label: this.tr('template') + ' · ' + (template?.name ?? this.tr('defaultSystemPrompt')),
          use: () => this.chooseTemplate(), disabled: Boolean(this.draft().submission) },
      ]);
    }
    const draft = this.draft();
    const editor = this.editing?.composer ? this.editing.model : undefined;
    const text = clean(draft.text);
    const caret = editor ? clean(editor.value.slice(0, editor.cursor)) : '';
    const visible = editor ? caret + '▏' + clean(editor.value.slice(editor.cursor)) : text;
    const lines = this.surface.wrap(visible || this.tr('messageInput'), Math.max(1, area.width - 2));
    const id = 'input:' + this.draftKey();
    const pages = this.pageState(id);
    if (editor) pages.v = Math.floor((this.surface.wrap(caret, Math.max(1, area.width - 2)).length - 1) / editorHeight);
    const inputBox = { x: area.x, y: editorY, width: area.width, height: editorHeight };
    const range = view.page(id, inputBox, lines.length, 0, pages, this.tr('messageInput'), region => this.horizontal(region));
    const slice = lines.slice(range.start, range.end);
    for (const [i, line] of slice.entries()) view.text(area.x, editorY + i, (i === 0 ? '› ' : '  ') + line, area.width,
      editor ? 'accent' : 'normal');
    view.control(area.x, editorY, area.width, {
      id: 'composer', label: this.tr('messageInput'), use: () => this.startEditing(), disabled: Boolean(pendingApproval(session)),
    }, '› ' + (slice[0] ?? ''));
    view.buttons({ ...area, y: editorY + editorHeight }, buttons);
    if (this.openingField === 'composer' && !this.editing) this.startEditing();
  }

  private timeline(view: View, area: TuiRect, session: Session): void {
    const viewport = this.body.viewport(this.data, session, area.width, this.language(), this.tr);
    const positions = this.preference.positions ??= {};
    const pages = positions[session.id] ??= { v: 0, h: 0, follow: true };
    if (!pages.follow && pages.anchor && (pages.width !== area.width || pages.size !== area.height || pages.length !== viewport.length)) {
      const line = viewport.offset(pages.anchor.id);
      if (line !== undefined) pages.v = Math.floor((line + pages.anchor.inset) / area.height);
    }
    const range = view.page('timeline:' + session.id, area, viewport.length, viewport.columns, pages, session.name, region => this.horizontal(region), 0);
    const nearest = viewport.locate(range.start);
    if (nearest) pages.anchor = { id: nearest.id, inset: Math.max(0, range.start - nearest.line) };
    pages.width = area.width;
    pages.size = area.height;
    pages.length = viewport.length;
    const visible = viewport.slice(range.start, range.end);
    const text = !pages.follow && pages.v < Math.ceil(viewport.length / area.height) - 1 ? this.tr('jumpLatest') : this.tr('conversationBody');
    view.control(area.x, area.y - 1, Math.min(area.width, this.surface.textWidth(text)),
      { id: 'conversation-body', label: text, use: () => { pages.follow = true; this.remember() } });
    for (const [i, row] of visible.entries()) {
      const content = row.wide ? this.surface.columns(row.text, range.left, area.width) : row.text;
      view.text(area.x, area.y + i, content, area.width, row.tone);
    }
  }

  private settingsView(view: View, area: TuiRect): void {
    const y = view.buttons({ ...area, y: area.y + 1 }, this.settings.sections()) + 1;
    const scope = 'settings:' + this.settings.section + ':' + (this.settings.providerId ?? '');
    view.list(scope, { ...area, y, height: Math.max(1, area.y + area.height - y) }, this.settings.rows(), this.pageState(scope),
      this.tr(this.settings.section === 'providers' ? 'modelProviders' : this.settings.section === 'mcp' ? 'mcpServer' : this.settings.section), region => this.horizontal(region), 0);
  }

  private paint(frame: TuiFrame): void {
    const { columns, rows } = frame;
    const theme = palettes[this.appearance().theme];
    const styles: Record<Tone | 'focus', TuiStyle> = {
      normal: { fg: theme.text, bg: theme.background }, muted: { fg: theme.muted, bg: theme.background },
      accent: { fg: theme.accent, bg: theme.background }, danger: { fg: theme.danger, bg: theme.background },
      focus: { fg: theme.background, bg: theme.accent },
    };
    frame.fill(styles.normal);
    if (columns < 12 || rows < 5) {
      frame.put(0, 0, this.status || this.tr('connected'), columns, styles.muted);
      return;
    }
    const current = this.currentSession();
    const approval = pendingApproval(current);
    const openedApproval = this.layers.findIndex(layer => layer.id.startsWith('approval:'));
    if (openedApproval >= 0 && this.layers[openedApproval]?.id !== 'approval:' + approval?.request.id) {
      while (this.layers.length > openedApproval) this.closeLayer();
    }
    if (this.preference.page === 'conversation' && approval && this.approvalShown !== approval.request.id && !this.activeLayer()) {
      this.editing = undefined;
      this.approval();
    }

    const mcpInput = current && this.data.mcpInputs.find(request => {
      for (let id: string | undefined = request.sessionId; id; id = this.data.sessions.find(item => item.id === id)?.parentId) {
        if (id === current.id) return true;
      }
      return false;
    });
    if (this.preference.page === 'conversation' && mcpInput && this.mcpInputShown !== mcpInput.id && !this.activeLayer()) {
      this.mcpInputShown = mcpInput.id;
      this.settings.mcp.input(mcpInput);
    }

    const limit = Math.min(columns, 118);
    const border = { x: Math.floor((columns - limit) / 2), y: 0, width: limit, height: rows };
    const content = { x: border.x + 2, y: 1, width: limit - 4, height: rows - 3 };
    if (this.preference.page === 'conversation' && !current && this.preference.session) this.preference.session = undefined;
    const title = this.preference.page === 'tree' ? this.tr('sessionTree')
      : this.preference.page === 'settings' ? this.tr('settings') : current?.name ?? this.tr('sessionHome');
    const view = new View(frame, this.surface, this.nav(this.preference.page), styles);
    view.box(border, title);
    if (this.preference.page === 'tree') this.treeView(view, content);
    else if (this.preference.page === 'settings') this.settingsView(view, content);
    else this.conversation(view, content);
    const pageLabel = 'F2 ' + this.tr('pageMenu');
    view.control(content.x, rows - 2, Math.min(content.width, this.surface.textWidth(pageLabel)), {
      id: 'page-menu', label: pageLabel, use: () => this.pageMenu(),
    });
    const notice = this.status || (current?.turns.at(-1)?.status === 'failed' ? current.turns.at(-1)?.error : '') || '';
    const left = this.surface.textWidth(pageLabel) + 2;
    const target = this.ssh?.state.target;
    const runtime = target ? this.tr(this.remoteOffline ? 'runtimeRemoteOffline' : 'runtimeRemote', { host: target.host })
      : this.ssh ? this.tr('runtimeLocal') : '';
    const navigation = this.editing ? this.tr('editingInput') : this.tr('navigationFocus');
    view.text(content.x + left, rows - 2, [runtime, notice || navigation].filter(Boolean).join('  ·  '),
      content.width - left, notice ? 'danger' : 'muted');
    const layer = this.activeLayer();
    view.finish(layer ? undefined : this.openingField, !layer, this.pageFocus);
    this.openingField = undefined;
    if (!layer) { this.pageFocus = undefined; this.view = view; return }

    const modal = new View(frame, this.surface, this.nav(layer.id), styles);
    const items = layer.rows();
    const width = Math.min(limit - 2, Math.max(24, Math.floor(limit * .78)));
    const height = Math.min(rows - 2, Math.max(5, items.length + (layer.status ? 4 : 3)));
    const area = { x: Math.floor((columns - width) / 2), y: Math.floor((rows - height) / 2), width, height };
    modal.clear(area);
    modal.box(area, layer.title);
    const list = { x: area.x + 2, y: area.y + 2, width: area.width - 4, height: Math.max(1, area.height - (layer.status ? 4 : 3)) };
    const pages = this.pageState(layer.id);
    if (layer.preferred) {
      const selected = items.findIndex(item => item.id === layer.preferred);
      if (selected >= 0) pages.v = Math.floor(selected / list.height);
    }
    modal.list(layer.id, list, items, pages, '', region => this.horizontal(region), area.y);
    if (layer.status) modal.text(list.x, area.y + area.height - 2, layer.status, list.width, 'accent');
    modal.finish(layer.preferred, true, this.pageFocus);
    this.pageFocus = undefined;
    layer.preferred = undefined;
    this.view = modal;
  }

  private refresh(): Promise<void> {
    if (this.snapshotRequest) return this.snapshotRequest;
    const revision = this.data.revision;
    const request = this.call<Omit<Snapshot, 'sessions'> & { sessions?: Snapshot['sessions'] }>('runtime.snapshot', {
      sessionRevision: this.data.revision, sessionBoot: this.data.cursor.boot,
    }).then(async next => {
      const previous = this.data.cursor;
      if (next.cursor.boot === previous.boot && next.cursor.sequence < previous.sequence) return;
      this.data = { ...next, sessions: next.sessions ?? this.data.sessions };
      if (this.ssh?.state.target) this.ssh.fonts = readTypography(await this.ssh.client.call('settings.get', { key: 'appearance' }));
      if (next.revision !== revision) this.acceptDrafts(await this.call<WorkbenchRecord[]>('workbench.list'));
    }).finally(() => { this.snapshotRequest = undefined });
    this.snapshotRequest = request;
    return request;
  }

  private async update(): Promise<void> {
    if (this.readPending || this.stopped) return;
    this.readPending = true;
    try { await this.refresh(); this.remoteOffline = false }
    catch (error) { this.status = errorText(error); this.remoteOffline = true }
    finally { this.readPending = false; this.surface.repaint() }
  }

  async run(): Promise<RuntimeSwitch | undefined> {
    const events = new AbortController();
    const screen = new AbortController();
    const finish = () => { this.stopped = true; screen.abort() };
    let nextRuntime: RuntimeSwitch | undefined;
    this.switchRuntime = next => { nextRuntime = next; finish() };
    let checkingExit = false;
    this.exit = () => {
      if (checkingExit || this.stopped || this.activeLayer()?.title === this.tr('quitTui')) return;
      checkingExit = true;
      void this.exitAffectsOthers().then(affects => {
        if (this.stopped) return;
        if (!affects) { finish(); return }
        this.menu(this.tr('quitTui'), [
          { id: 'impact', label: this.tr('tuiExitImpact'), disabled: true, use() {} },
          { id: 'cancel', label: this.tr('cancel'), use() {} },
          { id: 'quit', label: this.tr('stopRuntimeAndQuit'), use: finish },
        ], 'cancel');
        this.surface.repaint();
      }).finally(() => { checkingExit = false });
    };
    let pending: ReturnType<typeof setTimeout> | undefined;
    let latest = this.data.cursor;
    const scheduleUpdate = () => {
      if (pending || this.readPending || this.stopped) return;
      pending = setTimeout(() => {
        pending = undefined;
        const expected = latest;
        void this.update().then(() => {
          if (latest !== expected && newerThan(latest, this.data.cursor)) scheduleUpdate();
        });
      }, 42);
    };
    const changed = (cursor: EventCursor) => {
      if (!newerThan(cursor, this.data.cursor)) return;
      latest = cursor;
      scheduleUpdate();
    };
    const follow = async () => {
      while (!events.signal.aborted) {
        try {
          await this.update();
          await this.client.subscribe(changed, events.signal);
        } catch (error) {
          if (!events.signal.aborted) { this.remoteOffline = true; this.status = errorText(error); this.surface.repaint() }
        }
        if (!events.signal.aborted) await delay(750, undefined, { signal: events.signal }).catch(() => undefined);
      }
    };
    const input = (event: TuiInput) => {
      if (event.kind === 'key' && event.ctrl && event.name === 'c') {
        this.exit?.();
        return;
      }
      this.serial = this.serial.then(async () => {
        if (this.stopped) return;
        try { this.status = ''; await this.input(event) }
        catch (error) { this.status = errorText(error) }
        this.surface.repaint('input');
      });
    };
    const following = follow();
    try { await this.surface.run({ render: frame => this.paint(frame), input }, screen.signal) }
    finally {
      this.stopped = true;
      events.abort();
      clearTimeout(pending);
      if (this.preferenceTimer) this.save();
      const timeout = AbortSignal.timeout(1000);
      this.lifetime.abort();
      for (const { timer, write } of this.pendingDrafts.values()) {
        clearTimeout(timer);
        void this.writeDraft(write, timeout);
      }
      this.pendingDrafts.clear();
      const settled = Promise.allSettled(this.draftWrites.values());
      await Promise.race([settled, delay(1000, undefined, { ref: false, signal: timeout }).catch(() => undefined)]);
      await following;
    }
    return nextRuntime;
  }
}
export async function runTui(): Promise<void> {
  const scope = randomUUID();
  const runtime = await openInteractiveRuntime('tui', undefined, scope);
  try {
    const root = storagePaths().tui;
    mkdirSync(root, { recursive: true, mode: 0o700 });
    const control = runtime.client;
    let state = runtime.local ? await control.call<RuntimeConnection>('runtime.ssh.status').catch(() => undefined) : undefined;
    await withTuiFramework(async framework => {
      let notice = '';
      for (;;) {
        const client = state?.target ? await connectLocal(dataDirectory(), 'tui', { scope, route: state.target.route }) : control;
        if (!client) throw new Error('本机运行端未启动');
        const snap = await client.call<Snapshot>('runtime.snapshot');
        const file = join(root, encodeURIComponent(snap.tree) + '.json');
        const drafts = await client.call<WorkbenchRecord[]>('workbench.list');
        const fonts = state?.target ? readTypography(await control.call('settings.get', { key: 'appearance' })) : undefined;
        const tui = new Tui(client, snap, file, drafts, framework.createSurface(),
          path => framework.readAttachment(path), runtime.exitAffectsOthers, state && { client: control, state, fonts });
        if (notice) { tui.notify(notice); notice = '' }
        const next = await tui.run();
        if (!next) break;
        try { state = await control.call<RuntimeConnection>('runtime.ssh.' + next.action, next.action === 'use' ? { id: next.id } : {}) }
        catch (error) {
          notice = errorText(error);
          if (next.action === 'use') await control.call('runtime.ssh.cancel', { id: next.id }, AbortSignal.timeout(1000)).catch(() => {});
        }
      }
    });
  } finally { await runtime.close() }
}
